VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosMovimientos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Movimientos"
   ClientHeight    =   9360
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12405
   Icon            =   "SisCasaEmpeño0208020101.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9360
   ScaleWidth      =   12405
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Height          =   6495
      Left            =   60
      TabIndex        =   63
      Top             =   2820
      Width           =   12315
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Abonitos"
         Height          =   195
         Index           =   50
         Left            =   7260
         TabIndex        =   34
         Top             =   3180
         Width           =   2235
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Abonitos"
         Height          =   195
         Index           =   49
         Left            =   6180
         TabIndex        =   33
         Top             =   3180
         Width           =   915
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra Plata VIG"
         Height          =   195
         Index           =   48
         Left            =   7800
         TabIndex        =   26
         Top             =   1380
         Width           =   1635
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra Plata (Grs)"
         Height          =   195
         Index           =   47
         Left            =   7800
         TabIndex        =   24
         Top             =   1080
         Width           =   1755
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra Aparatos VIG"
         Height          =   195
         Index           =   46
         Left            =   7800
         TabIndex        =   32
         Top             =   2880
         Width           =   1875
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra Aparatos"
         Height          =   195
         Index           =   45
         Left            =   6180
         TabIndex        =   31
         Top             =   2880
         Width           =   2175
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Reporte de Préstamos del Día"
         Height          =   195
         Index           =   44
         Left            =   2580
         TabIndex        =   21
         Top             =   2880
         Width           =   3375
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Préstamos de Oro y Plata CONSOLIDADO"
         Height          =   255
         Index           =   43
         Left            =   6180
         TabIndex        =   30
         Top             =   2580
         Width           =   3315
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra de Oro y Plata CONSOLIDADO"
         Height          =   255
         Index           =   42
         Left            =   6180
         TabIndex        =   29
         Top             =   2280
         Width           =   3315
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Préstamos de Oro y Plata DETALLE"
         Height          =   195
         Index           =   41
         Left            =   6180
         TabIndex        =   28
         Top             =   1980
         Width           =   3315
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra de Oro y Plata DETALLE"
         Height          =   195
         Index           =   40
         Left            =   6180
         TabIndex        =   27
         Top             =   1680
         Width           =   3315
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra Oro VIG"
         Height          =   195
         Index           =   39
         Left            =   6180
         TabIndex        =   25
         Top             =   1380
         Width           =   1455
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra Oro (Grs)"
         Height          =   195
         Index           =   38
         Left            =   6180
         TabIndex        =   23
         Top             =   1080
         Width           =   1515
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compra de Oro y Plata (Pesos)"
         Height          =   195
         Index           =   37
         Left            =   6180
         TabIndex        =   22
         Top             =   780
         Width           =   3315
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Pagos"
         Height          =   195
         Index           =   36
         Left            =   2580
         TabIndex        =   19
         Top             =   2280
         Width           =   2175
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Préstamos Nuevos con Recuperación"
         Height          =   195
         Index           =   35
         Left            =   2580
         TabIndex        =   18
         Top             =   1980
         Width           =   3435
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Ventas de Joyería con Tarjeta de Crédito o Débito"
         Height          =   195
         Index           =   34
         Left            =   6300
         TabIndex        =   50
         Top             =   4680
         Width           =   4755
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Corte de Dólares por Billete"
         Height          =   195
         Index           =   33
         Left            =   8760
         TabIndex        =   54
         Top             =   5880
         Width           =   3075
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Compras de Oro y Plata"
         Height          =   195
         Index           =   32
         Left            =   240
         TabIndex        =   47
         Top             =   6060
         Width           =   5355
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Compras de Oro y Plata"
         Height          =   195
         Index           =   31
         Left            =   240
         TabIndex        =   46
         Top             =   5760
         Width           =   3495
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Salidas"
         Height          =   195
         Index           =   30
         Left            =   9840
         TabIndex        =   40
         Top             =   2280
         Width           =   2295
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Salidas de Caja"
         Height          =   195
         Index           =   29
         Left            =   9840
         TabIndex        =   39
         Top             =   1980
         Width           =   1935
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Capital Recuperado por Adjudicación"
         Height          =   195
         Index           =   28
         Left            =   2580
         TabIndex        =   16
         Top             =   1380
         Width           =   3255
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Entradas"
         Height          =   195
         Index           =   27
         Left            =   9840
         TabIndex        =   38
         Top             =   1680
         Width           =   2295
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Entradas a Caja"
         Height          =   195
         Index           =   26
         Left            =   9840
         TabIndex        =   37
         Top             =   1380
         Width           =   1935
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Gastos"
         Height          =   195
         Index           =   25
         Left            =   9840
         TabIndex        =   36
         Top             =   1080
         Width           =   2235
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Gastos Generales"
         Height          =   195
         Index           =   18
         Left            =   9840
         TabIndex        =   35
         Top             =   780
         Width           =   1935
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Dólares"
         Height          =   195
         Index           =   24
         Left            =   6300
         TabIndex        =   53
         Top             =   5880
         Width           =   2415
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Aportaciones y Retiros Dólares"
         Height          =   195
         Index           =   23
         Left            =   6300
         TabIndex        =   55
         Top             =   6180
         Width           =   4035
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Aportaciones y Retiros de Dólares"
         Height          =   195
         Index           =   22
         Left            =   8760
         TabIndex        =   52
         Top             =   5580
         Width           =   2775
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones Aportaciones y Retiros M N"
         Height          =   195
         Index           =   21
         Left            =   2580
         TabIndex        =   20
         Top             =   2580
         Width           =   3375
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Aportaciones y Retiros de Moneda Nacional"
         Height          =   195
         Index           =   20
         Left            =   2580
         TabIndex        =   17
         Top             =   1680
         Width           =   3615
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Joyería"
         Height          =   195
         Index           =   19
         Left            =   6300
         TabIndex        =   49
         Top             =   4380
         Width           =   2295
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Ventas de Joyería"
         Height          =   195
         Index           =   17
         Left            =   6300
         TabIndex        =   48
         Top             =   4080
         Width           =   2235
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Recuperación de Boletas Adjudicadas"
         Height          =   195
         Index           =   16
         Left            =   2580
         TabIndex        =   15
         Top             =   1080
         Width           =   3555
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Dólares"
         Height          =   195
         Index           =   9
         Left            =   6300
         TabIndex        =   51
         Top             =   5580
         Width           =   2355
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Notas de Crédito"
         Height          =   195
         Index           =   5
         Left            =   300
         TabIndex        =   12
         Top             =   2580
         Width           =   2415
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Bonificaciones de Comisiones por Liquidaciones Totales"
         Height          =   195
         Index           =   10
         Left            =   300
         TabIndex        =   41
         Top             =   3720
         Width           =   5475
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Bonificaciones de Comisiones por ReEstructura de Préstamo"
         Height          =   195
         Index           =   11
         Left            =   300
         TabIndex        =   42
         Top             =   4020
         Width           =   5295
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Bonificaciones de Comisiones por Abonos a Capital"
         Height          =   195
         Index           =   12
         Left            =   300
         TabIndex        =   43
         Top             =   4320
         Width           =   5235
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Bonificaciones de Capital y Comisiones por Cambio de Plan de Pago"
         Height          =   195
         Index           =   13
         Left            =   300
         TabIndex        =   44
         Top             =   4620
         Width           =   5355
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Bonificaciones de Comisiones por Cambiate a Tradicional"
         Height          =   195
         Index           =   14
         Left            =   300
         TabIndex        =   45
         Top             =   4920
         Width           =   4995
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Boletas Extemporánas"
         Height          =   195
         Index           =   15
         Left            =   300
         TabIndex        =   9
         Top             =   1680
         Width           =   1995
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Cancelaciones de Boletas"
         Height          =   195
         Index           =   8
         Left            =   2580
         TabIndex        =   14
         Top             =   780
         Width           =   2535
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Reportes por Extravío"
         Height          =   195
         Index           =   4
         Left            =   300
         TabIndex        =   11
         Top             =   2280
         Width           =   3135
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Recargos"
         Height          =   195
         Index           =   3
         Left            =   300
         TabIndex        =   10
         Top             =   1980
         Width           =   1935
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Adjudicaciones"
         Height          =   195
         Index           =   2
         Left            =   300
         TabIndex        =   13
         Top             =   2880
         Width           =   1875
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Pagos Totales"
         Height          =   195
         Index           =   1
         Left            =   300
         TabIndex        =   7
         Top             =   1080
         Width           =   2295
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Préstamos Nuevos"
         Height          =   195
         Index           =   0
         Left            =   300
         TabIndex        =   6
         Top             =   780
         Value           =   -1  'True
         Width           =   3195
      End
      Begin VB.OptionButton TipoReporte 
         Caption         =   "Pagos Almacenaje"
         Height          =   195
         Index           =   6
         Left            =   300
         TabIndex        =   8
         Top             =   1380
         Width           =   2355
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DETALLES DE CANCELACIONES DE PAGOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   240
         TabIndex        =   69
         Top             =   3240
         Width           =   5715
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "COMPRA DE ORO Y PLATA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   240
         TabIndex        =   68
         Top             =   5220
         Width           =   5715
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "FLUJO DE CAJA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   9780
         TabIndex        =   67
         Top             =   300
         Width           =   2355
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "JOYERIA"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   6180
         TabIndex        =   66
         Top             =   3540
         Width           =   5955
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DOLARES"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   6180
         TabIndex        =   65
         Top             =   5040
         Width           =   5955
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MOVIMIENTOS DIARIOS DE TRADICIONAL Y PAGOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   240
         TabIndex        =   64
         Top             =   300
         Width           =   9315
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Left            =   60
      TabIndex        =   57
      Top             =   840
      Width           =   12315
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
         Left            =   180
         ScaleHeight     =   315
         ScaleWidth      =   11955
         TabIndex        =   62
         TabStop         =   0   'False
         Top             =   1440
         Width           =   12015
      End
      Begin VB.ComboBox Usuario 
         Height          =   315
         Left            =   1740
         TabIndex        =   4
         Top             =   660
         Width           =   10455
      End
      Begin VB.ComboBox CategoriaPrestamo 
         Height          =   315
         Left            =   1740
         TabIndex        =   5
         Top             =   1020
         Width           =   10455
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   3000
         Picture         =   "SisCasaEmpeño0208020101.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5700
         Picture         =   "SisCasaEmpeño0208020101.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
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
         Index           =   0
         Left            =   1740
         TabIndex        =   0
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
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
         Index           =   1
         Left            =   4440
         TabIndex        =   2
         Top             =   300
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label6 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   180
         TabIndex        =   61
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label Label3 
         Caption         =   "Categoría Préstamo:"
         Height          =   195
         Left            =   180
         TabIndex        =   60
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   59
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3480
         TabIndex        =   58
         Top             =   360
         Width           =   1155
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   56
      Top             =   0
      Width           =   12405
      _ExtentX        =   21881
      _ExtentY        =   1588
      ButtonWidth     =   3598
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "          F6 Confirmar          "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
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
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020101.frx":34DA
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Imprimir 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBReportesDiariosMovimientos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosMovimientos
'   ARCHIVO     : SisCasaEmpeño0208020101.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: MOVIMIENTOS
'   FECHA INICIO: 04-MAR-2011
'   FECHA U.MOD.: 21-FEB-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim NombreReporte As String
Dim NombreRPT As String
Dim VCapitalRecuperado As Double
Dim VInteresCobrado As Double
Dim VTipoRecargo As String
Dim VAjusteFinal As Double
Dim VUsuario As String
Dim VCategoria As String
Dim VCliente As String
Dim VTipoCliente As String
Dim VDescripcion As String
Dim VTP As String
Dim VPago As Double
Dim VVentas As Double
Dim VSeparado As Double
Dim VLiquidacion As Double
Dim VPagoLiquidacion As Double
Dim VMotivo As String
Dim VDolares(6, 4) As Long
Dim TDolares(4) As Double
Dim VPagos As Long
Dim VAdjudicacion As Long
Dim J As Integer
Dim VSucursalOrigen As String
Dim VSucursalDestino As String
Dim VFecha As String
Dim VModo As String
Dim VDatos(4, 3) As Double
Dim VValores(30) As Double
Dim RValores(30) As Double
Dim PValores(30) As Double
Dim DiezValores(30) As Double
Dim DValores(30) As String
Dim DPValores(30) As String
Dim IndicePARAMETRO As Integer
Dim VFactorOro(15) As Double
Dim VFactor As Double
Dim VPrecioPromedio As Double
Dim VGramos As Double
Dim VCapitalSeparado As Double
Dim VRecargos(10, 2) As Double
Dim VInteresAlmacenaje As Double
Dim VInteresAdministracion As Double
Dim VInteresCustodia As Double
Dim VInteresInteresDividido As Double
Dim VInteresIvaInteres As Double
Dim VTotal As Double
Dim LBonificacion As String
Dim VBonificacion As Double
Dim PBonificacion As Double
Dim VAjuste As Double
Dim VBInteresAlmacenaje As Double
Dim VBInteresAdministracion As Double
Dim VBInteresCustodia As Double
Dim VBInteresInteresDividido As Double
Dim VBInteresIvaInteres As Double
Dim VInteres As Double
Dim VIvaInteres As Double
Dim VBonificaciones As Double
Dim VTipoPrestamo As String
Dim VPrestamoPF As Double
Dim VComisionPF As Double
Dim VBonificacionPF As Double
Dim VPrestamoTR As Double
Dim VComisionTR As Double
Dim VBonificacionTR As Double
Dim VPrestamoCOM As Double
Dim VComisionCOM As Double
Dim VBonificacionCOM As Double
Private Sub CategoriaPrestamo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub CategoriaPrestamo_KeyPress(KeyAscii As Integer)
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
    '----- Cargo Usuarios
    CargaUsuarios
    '----- Cargo Categorías Préstamos
    CargaCategoriasPrestamos
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Frame1.Enabled = False
    Frame2.Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Usuario.Enabled = False
    CategoriaPrestamo.Enabled = False
    DoEvents
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    Screen.MousePointer = 11
    IndicePARAMETRO = 0
    SwSALIR = 1
    Sql1 = "": Sql2 = ""
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEBoletas.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Valido Categoría de Préstamo
    If CategoriaPrestamo.Text <> "TODAS" Then
       Sql2 = " AND SICAEBoletas.NoCategoria = " & DameNumeroCategoria(CategoriaPrestamo.Text) & " "
    End If
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosBUFFER")
    SBUFFER.Execute ("DELETE FROM CorteDolaresBilleteBUFFER")
    SBUFFER.Execute ("DELETE FROM CorteDolaresBilleteTotalesBUFFER")
    SBUFFER.Execute ("DELETE FROM ReportePagosCanceladosBUFFER")
    SBUFFER.Execute ("DELETE FROM EnajenacionAutomaticaBUFFER")
    '----- Genero Buffer de Impresión
    If TipoReporte(0).Value = True Then
       '----- Préstamos Nuevos
       GeneraPrestamosNuevos
       NombreRPT = "Sicae0208020101-100.RPT"
       NombreReporte = "MOVIMIENTOS (PRESTAMOS NUEVOS)"
    End If
    If TipoReporte(35).Value = True Then
       '----- Préstamos Nuevos con Recuperación
       GeneraPrestamosNuevosRecuperacion
       NombreRPT = "Sicae0208020101-101.RPT"
       NombreReporte = "MOVIMIENTOS (PRESTAMOS NUEVOS CON RECUPERACION)"
    End If
    If TipoReporte(1).Value = True Then
       '----- Pagos
       GeneraPagos
       NombreRPT = "Sicae0208020101-102.RPT"
       NombreReporte = "MOVIMIENTOS (TRADICIONAL Y PAGOS)"
    End If
    If TipoReporte(15).Value = True Then
       '----- Pagos por Boletas Extemporáneas
       GeneraBoletasExtemporaneas
       NombreRPT = "Sicae0208020101-103.RPT"
       NombreReporte = "MOVIMIENTOS (LIQUIDACION DE BOLETAS EXTEMPORANEAS)"
    End If
    If TipoReporte(6).Value = True Then
       '----- Pagos Almacenaje
       GeneraPagosAlmacenaje
       NombreRPT = "Sicae0208020101-104.RPT"
       NombreReporte = "MOVIMIENTOS (PAGOS ALMACENAJE)"
    End If
    If TipoReporte(36).Value = True Then
       '----- Cancelaciones de Pagos
       GeneraPagosCancelados
       NombreRPT = "Sicae0208020101-105.RPT"
       NombreReporte = "MOVIMIENTOS (PAGOS CANCELADOS)"
    End If
    If TipoReporte(37).Value = True Then
       '----- Compra de Oro y Plata Pesos
       GeneraVentasOroPlataPesos
       NombreRPT = "Sicae0208020101-106.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE ORO Y PLATA PESOS)"
    End If
    If TipoReporte(38).Value = True Then
       '----- Compra de Oro Gramos
       GeneraVentasOroGramos
       NombreRPT = "Sicae0208020101-107.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE ORO GRAMOS)"
    End If
    If TipoReporte(47).Value = True Then
       '----- Compra de Plata Gramos
       GeneraVentasPlataGramos
       NombreRPT = "Sicae0208020101-108.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE PLATA GRAMOS)"
    End If
    If TipoReporte(39).Value = True Then
       '----- Compra de Oro VIGENTE
       GeneraVentasOroVigente
       NombreRPT = "Sicae0208020101-109.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE ORO VIGENTE)"
    End If
    If TipoReporte(48).Value = True Then
       '----- Compra de Plata VIGENTE
       GeneraVentasPlataVigente
       NombreRPT = "Sicae0208020101-110.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE PLATA VIGENTE)"
    End If
    If TipoReporte(40).Value = True Then
       '----- Compra de Oro y Plata DETALLE
       GeneraCompraOroPlataDetalle
       NombreRPT = "Sicae0208020101-111.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE ORO Y PLATA DETALLE)"
    End If
    If TipoReporte(41).Value = True Then
       '----- Préstamos de Oro y Plata DETALLE
       GeneraPrestamoOroPlataDetalle
       NombreRPT = "Sicae0208020101-112.RPT"
       NombreReporte = "MOVIMIENTOS (PRESTAMOS DE ORO Y PLATA DETALLE)"
    End If
    If TipoReporte(42).Value = True Then
       '----- Compra de Oro CONSOLIDADO
       GeneraOroConsolidado " = 1 ", " IN (1,7) ", " = 'TR' ", "C"
       NombreRPT = "Sicae0208020101-113.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE ORO Y PLATA CONSOLIDADO)"
    End If
    If TipoReporte(43).Value = True Then
       '----- Préstamos de Oro CONSOLIDADO
       GeneraOroConsolidado " <> 1 ", " IN (1,2,3,7) ", " IN ('TR','PF') ", "P"
       NombreRPT = "Sicae0208020101-114.RPT"
       NombreReporte = "MOVIMIENTOS (PRESTAMOS DE ORO Y PLATA CONSOLIDADO)"
    End If
    If TipoReporte(45).Value = True Then
       '----- Compra de Aparatos
       GeneraVentasAparatos
       NombreRPT = "Sicae0208020101-115.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE APARATOS)"
    End If
    If TipoReporte(46).Value = True Then
       '----- Compra de Aparatos VIGENTE
       GeneraVentasAparatosVigente
       NombreRPT = "Sicae0208020101-116.RPT"
       NombreReporte = "MOVIMIENTOS (COMPRA DE APARATOS VIGENTE)"
    End If
    If TipoReporte(3).Value = True Then
       '----- Recargos
       GeneraPagosAcumulados "1, 4, 6, 11, 12, 13, 14", "RECARGOS"
       NombreRPT = "Sicae0208020101-117.RPT"
       NombreReporte = "MOVIMIENTOS (RECARGOS)"
    End If
    If TipoReporte(4).Value = True Then
       '----- Reportes por Extravío
       GeneraPagosAcumulados "3, 15", "REPORTES POR EXTRAVIO"
       NombreRPT = "Sicae0208020101-118.RPT"
       NombreReporte = "MOVIMIENTOS (REPORTES POR EXTRAVIO)"
    End If
    If TipoReporte(5).Value = True Then
       '----- Notas de Crédito
       GeneraNotasCredito
       NombreRPT = "Sicae0208020101-119.RPT"
       NombreReporte = "MOVIMIENTOS (NOTAS DE CREDITO)"
    End If
    If TipoReporte(8).Value = True Then
       '----- Cancelaciones de Boletas
       GeneraCancelacionesBoletas
       NombreRPT = "Sicae0208020101-120.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE BOLETAS)"
    End If
    If TipoReporte(2).Value = True Then
       '----- Adjudicaciones
       GeneraAdjudicaciones
       NombreRPT = "Sicae0208020101-121.RPT"
       NombreReporte = "MOVIMIENTOS (ADJUDICACIONES)"
    End If
    If TipoReporte(16).Value = True Then
       '----- Recuperación de Boletas Adjudicadas
       GeneraRecuperacionAdjudicacion
       NombreRPT = "Sicae0208020101-122.RPT"
       NombreReporte = "MOVIMIENTOS (RECUPERACION DE BOLETAS ADJUDICADAS)"
    End If
    If TipoReporte(28).Value = True Then
       '----- Capital Recuperado por Adjudicación
       GeneraCaptialRecuperadoAdjudicacion
       NombreRPT = "Sicae0208020101-123.RPT"
       NombreReporte = "MOVIMIENTOS (CAPITAL RECUPERADO POR ADJUDICACION)"
    End If
    If TipoReporte(20).Value = True Then
       '----- Aportaciones y Retiros de Moneda Nacional
       GeneraAportacionesRetirosMonedaNacional "A"
       NombreRPT = "Sicae0208020101-124.RPT"
       NombreReporte = "MOVIMIENTOS (APORTACIONES Y RETIROS MONEDA NACIONAL)"
    End If
    If TipoReporte(21).Value = True Then
       '----- Cancelaciones de Aportaciones y Retiros de Moneda Nacional
       GeneraAportacionesRetirosMonedaNacional "C"
       NombreRPT = "Sicae0208020101-125.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE APORTA. Y RETIROS M.N.)"
    End If
    If TipoReporte(44).Value = True Then
       '----- Reporte de Préstamos del Día
       GeneraPrestamosDelDia
       NombreRPT = "Sicae0208020101-126.RPT"
       NombreReporte = "MOVIMIENTOS (REPORTE DE PRESTAMOS DEL DIA)"
    End If
    If TipoReporte(17).Value = True Then
       '----- Venta de Joyería
       GeneraVentaJoyeria
       NombreRPT = "Sicae0208020101-127.RPT"
       NombreReporte = "MOVIMIENTOS (VENTA DE JOYERIA)"
    End If
    If TipoReporte(19).Value = True Then
       '----- Cancelaciones de Venta de Joyería
       GeneraCancelacionesVentaJoyeria
       NombreRPT = "Sicae0208020101-128.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE VENTA DE JOYERIA)"
    End If
    If TipoReporte(34).Value = True Then
       '----- Venta de Joyería a Crédito
       GeneraVentaJoyeriaCredito
       NombreRPT = "Sicae0208020101-129.RPT"
       NombreReporte = "MOVIMIENTOS (VENTA DE JOYERIA A CREDITO)"
    End If
    If TipoReporte(18).Value = True Then
       '----- Gastos Generales
       GeneraGastosGenerales
       NombreRPT = "Sicae0208020101-130.RPT"
       NombreReporte = "MOVIMIENTOS (GASTOS GENERALES)"
    End If
    If TipoReporte(25).Value = True Then
       '----- Cancelaciones de Gastos Generales
       GeneraCancelacionesGastosGenerales
       NombreRPT = "Sicae0208020101-131.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE GASTOS GENERALES)"
    End If
    If TipoReporte(26).Value = True Then
       '----- Entradas a Caja
       GeneraEntradasCaja
       NombreRPT = "Sicae0208020101-132.RPT"
       NombreReporte = "MOVIMIENTOS (ENTRADAS A CAJA)"
    End If
    If TipoReporte(27).Value = True Then
       '----- Cancelaciones de Entradas a Caja
       GeneraCancelacionesEntradasCaja
       NombreRPT = "Sicae0208020101-133.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE ENTRADAS A CAJA)"
    End If
    If TipoReporte(29).Value = True Then
       '----- Salidas de Caja
       GeneraSalidasCaja
       NombreRPT = "Sicae0208020101-134.RPT"
       NombreReporte = "MOVIMIENTOS (SALIDAS DE CAJA)"
    End If
    If TipoReporte(30).Value = True Then
       '----- Cancelaciones de Salidas de Caja
       GeneraCancelacionesSalidasCaja
       NombreRPT = "Sicae0208020101-135.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE SALIDAS DE CAJA)"
    End If
    If TipoReporte(9).Value = True Then
       '----- Movimientos de Dólares
       GeneraDolares
       NombreRPT = "Sicae0208020101-136.RPT"
       NombreReporte = "MOVIMIENTOS (MOVIMIENTOS DE DOLARES)"
    End If
    If TipoReporte(22).Value = True Then
       '----- Aportaciones y Retiros de Dólares
       GeneraAportacionesRetirosDolares "A"
       NombreRPT = "Sicae0208020101-137.RPT"
       NombreReporte = "MOVIMIENTOS (APORTACIONES Y RETIROS DOLARES)"
    End If
    If TipoReporte(24).Value = True Then
       '----- Cancelaciones de Dólares
       GeneraCancelacionesDolares
       NombreRPT = "Sicae0208020101-138.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE DOLARES)"
    End If
    If TipoReporte(23).Value = True Then
       '----- Cancelaciones de Aportaciones y Retiros de Dólares
       GeneraAportacionesRetirosDolares "C"
       NombreRPT = "Sicae0208020101-139.RPT"
       NombreReporte = "MOVIMIENTOS (CANCELACIONES DE APORTA. Y RETIROS DOLARES)"
    End If
    If TipoReporte(33).Value = True Then
       '----- Corte de Dólares por Billete
       GeneraCorteDolaresBillete
       NombreRPT = "Sicae0208020101-140.RPT"
       NombreReporte = "MOVIMIENTOS (CORTE DE DOLARES POR BILLETE)"
    End If
    If TipoReporte(10).Value = True Then
       '----- Cancelaciones de Comisiones por Liquidaciones Anticipadas
       GeneraCancelacionesLiquidaciones
       NombreRPT = "Sicae0208020101-141.RPT"
       NombreReporte = "BONIFICACIONES DE COMISIONES POR LIQUIDACIONES TOTALES (PAGOS)"
    End If
    If TipoReporte(11).Value = True Then
       '----- Cancelaciones de Comisiones por ReEstructura de Prestamo
       GeneraCancelacionesReestructuraPrestamo
       NombreRPT = "Sicae0208020101-142.RPT"
       NombreReporte = "BONIFICACIONES DE COM. POR REESTRUCTURA DE PRESTAMO (PAGOS)"
    End If
    If TipoReporte(12).Value = True Then
       '----- Cancelaciones de Comisiones por Abono a Capital
       GeneraCancelacionesAbonoCapital
       NombreRPT = "Sicae0208020101-143.RPT"
       NombreReporte = "BONIFICACIONES DE COMISIONES POR ABONO A CAPITAL (PAGOS)"
    End If
    If TipoReporte(13).Value = True Then
       '----- Cancelaciones de Capital y Comisiones por Cambio de Plan de Pago
       GeneraCancelacionesPlanPago
       NombreRPT = "Sicae0208020101-144.RPT"
       NombreReporte = "BONIFICACIONES DE CAP. Y COM. POR CAMBIO PLAN PAGO (PAGOS)"
    End If
    If TipoReporte(14).Value = True Then
       '----- Cancelaciones de Comisiones por Cambiate a Plan Tradicional
       GeneraCancelacionesCambiateTradicional
       NombreRPT = "Sicae0208020101-145.RPT"
       NombreReporte = "BONIFICACIONES DE COM. POR CAMBIATE A TRADICIONAL (PAGOS)"
    End If
    If TipoReporte(31).Value = True Then
       '----- Compras de Oro y Plata
       GeneraComprasOroPlata
       NombreRPT = "Sicae0208020101-147.RPT"
       NombreReporte = "COMPRAS DE ORO Y PLATA"
    End If
    If TipoReporte(32).Value = True Then
       '----- Cancelaciones de Compras de Oro y Plata
       GeneraCancelacionesComprasOroPlata
       NombreRPT = "Sicae0208020101-148.RPT"
       NombreReporte = "CANCELACIONES DE COMPRAS DE ORO Y PLATA"
    End If
    If TipoReporte(49).Value = True Then
       '----- Abonitos
       GeneraAbonitos
       NombreRPT = "Sicae0208020101-149.RPT"
       NombreReporte = "ABONITOS"
    End If
    If TipoReporte(50).Value = True Then
       '----- Cancelaciones de Abonitos
       GeneraCancelacionAbonitos
       NombreRPT = "Sicae0208020101-150.RPT"
       NombreReporte = "CANCELACIONES DE ABONITOS"
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    If TipoReporte(33).Value = True Then
       Sql = "SELECT * FROM CorteDolaresBilleteBUFFER"
    Else
       If TipoReporte(36).Value = True Then
          Sql = "SELECT * FROM ReportePagosCanceladosBUFFER"
       Else
          If TipoReporte(38).Value = True Or TipoReporte(39).Value = True Or TipoReporte(46).Value = True Or TipoReporte(47).Value = True Or TipoReporte(48).Value = True Or TipoReporte(15).Value = True Or TipoReporte(2).Value = True Then
             Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER"
          Else
             Sql = "SELECT * FROM ReporteMovimientosBUFFER"
          End If
       End If
    End If
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       Frame1.Enabled = True
       Frame2.Enabled = True
       Fecha(0).Enabled = True
       Fecha(1).Enabled = True
       CatFechas(0).Enabled = True
       CatFechas(1).Enabled = True
       Usuario.Enabled = True
       CategoriaPrestamo.Enabled = True
       Avance.Cls
       SwSALIR = 0
       Mensaje "NO hay Datos que Imprimir"
       D2.Close
       Fecha(0).SetFocus
       Exit Sub
    End If
    D2.Close
    '----- Reporte de Movimientos Diarios
    SCRParametro = "": SCROrden = 0
    VCRParametros = 8
    VCRReporte = NombreRPT
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = NombreReporte
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    TCRParametros(8) = "Rango": CRParametros(8) = "DEL " + Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">") + " AL " + Format(Format(Fecha(1).Text, "dd-mmm-yyyy"), ">")
    If TipoReporte(15).Value = True Or TipoReporte(2).Value = True Then
       TCRParametros(9) = "Categoria": CRParametros(9) = CategoriaPrestamo.Text
       VCRParametros = VCRParametros + 1
       For I = 1 To 27
           IndicePARAMETRO = IndicePARAMETRO + 1
           '----- Incremento Parámetro
           VCRParametros = VCRParametros + 1
           '----- Mando Parámetro al Reporte
           TCRParametros(VCRParametros) = "DValor" + Format(IndicePARAMETRO, "00"): CRParametros(VCRParametros) = DValores(I)
       Next I
    End If
    If TipoReporte(38).Value = True Or TipoReporte(39).Value = True Then
       For I = 1 To 21
           IndicePARAMETRO = IndicePARAMETRO + 1
           '----- Incremento Parámetro
           VCRParametros = VCRParametros + 1
           '----- Mando Parámetro al Reporte
           TCRParametros(VCRParametros) = "DValor" + Format(IndicePARAMETRO, "00"): CRParametros(VCRParametros) = DValores(I)
       Next I
    End If
    If TipoReporte(47).Value = True Or TipoReporte(48).Value = True Then
       For I = 1 To 6
           IndicePARAMETRO = IndicePARAMETRO + 1
           '----- Incremento Parámetro
           VCRParametros = VCRParametros + 1
           '----- Mando Parámetro al Reporte
           TCRParametros(VCRParametros) = "DValor" + Format(IndicePARAMETRO, "00"): CRParametros(VCRParametros) = DPValores(I)
       Next I
    End If
    If TipoReporte(42).Value = True Or TipoReporte(43).Value = True Then
       '----- Incremento Parámetro
       VCRParametros = 65
       '----- Mando Gramos Totales
       TCRParametros(9) = "VValor01": CRParametros(9) = Format(VValores(1), "###,##0.00")
       TCRParametros(10) = "VValor02": CRParametros(10) = Format(VValores(2), "###,##0.00")
       TCRParametros(11) = "VValor03": CRParametros(11) = Format(VValores(3), "###,##0.00")
       TCRParametros(12) = "VValor04": CRParametros(12) = Format(VValores(4), "###,##0.00")
       TCRParametros(13) = "VValor05": CRParametros(13) = Format(VValores(5), "###,##0.00")
       TCRParametros(14) = "VValor06": CRParametros(14) = Format(VValores(6), "###,##0.00")
       TCRParametros(15) = "VValor07": CRParametros(15) = Format(VValores(7), "###,##0.00")
       TCRParametros(16) = "VValor08": CRParametros(16) = Format(VValores(8), "###,##0.00")
       TCRParametros(17) = "VValor09": CRParametros(17) = Format(VValores(9), "###,##0.00")
       TCRParametros(18) = "VValor10": CRParametros(18) = Format(VValores(10), "###,##0.00")
       TCRParametros(19) = "VValor11": CRParametros(19) = Format(VValores(11), "###,##0.00")
       TCRParametros(20) = "VValor12": CRParametros(20) = Format(VValores(12), "###,##0.00")
       TCRParametros(21) = "VValor13": CRParametros(21) = Format(VValores(13), "###,##0.00")
       TCRParametros(22) = "VValor14": CRParametros(22) = Format(VValores(20), "###,##0.00")
       TCRParametros(23) = "VValor15": CRParametros(23) = Format(VValores(21), "###,##0.00")
       TCRParametros(24) = "VValor16": CRParametros(24) = Format(VValores(22), "###,##0.00")
       TCRParametros(25) = "VValor17": CRParametros(25) = Format(VValores(23), "###,##0.00")
       TCRParametros(26) = "VValor18": CRParametros(26) = Format(VValores(24), "###,##0.00")
       TCRParametros(27) = "VValor19": CRParametros(27) = Format(VValores(25), "###,##0.00")
       '----- Mando Pesos Totales
       TCRParametros(28) = "PValor01": CRParametros(28) = Format(PValores(1), "###,###,##0.00")
       TCRParametros(29) = "PValor02": CRParametros(29) = Format(PValores(2), "###,###,##0.00")
       TCRParametros(30) = "PValor03": CRParametros(30) = Format(PValores(3), "###,###,##0.00")
       TCRParametros(31) = "PValor04": CRParametros(31) = Format(PValores(4), "###,###,##0.00")
       TCRParametros(32) = "PValor05": CRParametros(32) = Format(PValores(5), "###,###,##0.00")
       TCRParametros(33) = "PValor06": CRParametros(33) = Format(PValores(6), "###,###,##0.00")
       TCRParametros(34) = "PValor07": CRParametros(34) = Format(PValores(7), "###,###,##0.00")
       TCRParametros(35) = "PValor08": CRParametros(35) = Format(PValores(8), "###,###,##0.00")
       TCRParametros(36) = "PValor09": CRParametros(36) = Format(PValores(9), "###,###,##0.00")
       TCRParametros(37) = "PValor10": CRParametros(37) = Format(PValores(10), "###,###,##0.00")
       TCRParametros(38) = "PValor11": CRParametros(38) = Format(PValores(11), "###,###,##0.00")
       TCRParametros(39) = "PValor12": CRParametros(39) = Format(PValores(12), "###,###,##0.00")
       TCRParametros(40) = "PValor13": CRParametros(40) = Format(PValores(13), "###,###,##0.00")
       TCRParametros(41) = "PValor14": CRParametros(41) = Format(PValores(20), "###,###,##0.00")
       TCRParametros(42) = "PValor15": CRParametros(42) = Format(PValores(21), "###,###,##0.00")
       TCRParametros(43) = "PValor16": CRParametros(43) = Format(PValores(22), "###,###,##0.00")
       TCRParametros(44) = "PValor17": CRParametros(44) = Format(PValores(23), "###,###,##0.00")
       TCRParametros(45) = "PValor18": CRParametros(45) = Format(PValores(24), "###,###,##0.00")
       TCRParametros(46) = "PValor19": CRParametros(46) = Format(PValores(25), "###,###,##0.00")
       '----- Mando Precios Promedios
       If VValores(1) = 0 Then
          TCRParametros(47) = "PCValor01": CRParametros(47) = "0.00"
       Else
          TCRParametros(47) = "PCValor01": CRParametros(47) = Format(PValores(1) / VValores(1), "###,###,##0.00")
       End If
       If VValores(2) = 0 Then
          TCRParametros(48) = "PCValor02": CRParametros(48) = "0.00"
       Else
          TCRParametros(48) = "PCValor02": CRParametros(48) = Format(PValores(2) / VValores(2), "###,###,##0.00")
       End If
       If VValores(3) = 0 Then
          TCRParametros(49) = "PCValor03": CRParametros(49) = "0.00"
       Else
          TCRParametros(49) = "PCValor03": CRParametros(49) = Format(PValores(3) / VValores(3), "###,###,##0.00")
       End If
       If VValores(4) = 0 Then
          TCRParametros(50) = "PCValor04": CRParametros(50) = "0.00"
       Else
          TCRParametros(50) = "PCValor04": CRParametros(50) = Format(PValores(4) / VValores(4), "###,###,##0.00")
       End If
       If VValores(5) = 0 Then
          TCRParametros(51) = "PCValor05": CRParametros(51) = "0.00"
       Else
          TCRParametros(51) = "PCValor05": CRParametros(51) = Format(PValores(5) / VValores(5), "###,###,##0.00")
       End If
       If VValores(6) = 0 Then
          TCRParametros(52) = "PCValor06": CRParametros(52) = "0.00"
       Else
          TCRParametros(52) = "PCValor06": CRParametros(52) = Format(PValores(6) / VValores(6), "###,###,##0.00")
       End If
       If VValores(7) = 0 Then
          TCRParametros(53) = "PCValor07": CRParametros(53) = "0.00"
       Else
          TCRParametros(53) = "PCValor07": CRParametros(53) = Format(PValores(7) / VValores(7), "###,###,##0.00")
       End If
       If VValores(8) = 0 Then
          TCRParametros(54) = "PCValor08": CRParametros(54) = "0.00"
       Else
          TCRParametros(54) = "PCValor08": CRParametros(54) = Format(PValores(8) / VValores(8), "###,###,##0.00")
       End If
       If VValores(9) = 0 Then
          TCRParametros(55) = "PCValor09": CRParametros(55) = "0.00"
       Else
          TCRParametros(55) = "PCValor09": CRParametros(55) = Format(PValores(9) / VValores(9), "###,###,##0.00")
       End If
       If VValores(10) = 0 Then
          TCRParametros(56) = "PCValor10": CRParametros(56) = "0.00"
       Else
          TCRParametros(56) = "PCValor10": CRParametros(56) = Format(PValores(10) / VValores(10), "###,###,##0.00")
       End If
       If VValores(11) = 0 Then
          TCRParametros(57) = "PCValor11": CRParametros(57) = "0.00"
       Else
          TCRParametros(57) = "PCValor11": CRParametros(57) = Format(PValores(11) / VValores(11), "###,###,##0.00")
       End If
       If VValores(12) = 0 Then
          TCRParametros(58) = "PCValor12": CRParametros(58) = "0.00"
       Else
          TCRParametros(58) = "PCValor12": CRParametros(58) = Format(PValores(12) / VValores(12), "###,###,##0.00")
       End If
       If VValores(13) = 0 Then
          TCRParametros(59) = "PCValor13": CRParametros(59) = "0.00"
       Else
          TCRParametros(59) = "PCValor13": CRParametros(59) = Format(PValores(13) / VValores(13), "###,###,##0.00")
       End If
       If VValores(20) = 0 Then
          TCRParametros(60) = "PCValor14": CRParametros(60) = "0.00"
       Else
          TCRParametros(60) = "PCValor14": CRParametros(60) = Format(PValores(20) / VValores(20), "###,###,##0.00")
       End If
       If VValores(21) = 0 Then
          TCRParametros(61) = "PCValor15": CRParametros(61) = "0.00"
       Else
          TCRParametros(61) = "PCValor15": CRParametros(61) = Format(PValores(21) / VValores(21), "###,###,##0.00")
       End If
       If VValores(22) = 0 Then
          TCRParametros(62) = "PCValor16": CRParametros(62) = "0.00"
       Else
          TCRParametros(62) = "PCValor16": CRParametros(62) = Format(PValores(22) / VValores(22), "###,###,##0.00")
       End If
       If VValores(23) = 0 Then
          TCRParametros(63) = "PCValor17": CRParametros(63) = "0.00"
       Else
          TCRParametros(63) = "PCValor17": CRParametros(63) = Format(PValores(23) / VValores(23), "###,###,##0.00")
       End If
       If VValores(24) = 0 Then
          TCRParametros(64) = "PCValor18": CRParametros(64) = "0.00"
       Else
          TCRParametros(64) = "PCValor18": CRParametros(64) = Format(PValores(24) / VValores(24), "###,###,##0.00")
       End If
       If VValores(25) = 0 Then
          TCRParametros(65) = "PCValor19": CRParametros(65) = "0.00"
       Else
          TCRParametros(65) = "PCValor19": CRParametros(65) = Format(PValores(25) / VValores(25), "###,###,##0.00")
       End If
    End If
    If TipoReporte(3).Value = True Then
       '----- Incremento Parámetro
       VCRParametros = 29
       '----- Totales de PAGOS
       TCRParametros(9) = "VRecargoPF01": CRParametros(9) = Format(VRecargos(1, 1), "###,##0.00")
       TCRParametros(10) = "VRecargoPF02": CRParametros(10) = Format(VRecargos(2, 1), "###,##0.00")
       TCRParametros(11) = "VRecargoPF03": CRParametros(11) = Format(VRecargos(3, 1), "###,##0.00")
       TCRParametros(12) = "VRecargoPF04": CRParametros(12) = Format(VRecargos(4, 1), "###,##0.00")
       TCRParametros(13) = "VRecargoPF05": CRParametros(13) = Format(VRecargos(5, 1), "###,##0.00")
       TCRParametros(14) = "VRecargoPF06": CRParametros(14) = Format(VRecargos(6, 1), "###,##0.00")
       TCRParametros(15) = "VRecargoTotalPF": CRParametros(15) = Format(VRecargos(1, 1) + VRecargos(2, 1) + VRecargos(3, 1) + VRecargos(4, 1) + VRecargos(5, 1) + VRecargos(6, 1), "###,##0.00")
       '----- Totales de TRADICIONAL
       TCRParametros(16) = "VRecargoTR01": CRParametros(16) = Format(VRecargos(1, 2), "###,##0.00")
       TCRParametros(17) = "VRecargoTR02": CRParametros(17) = Format(VRecargos(2, 2), "###,##0.00")
       TCRParametros(18) = "VRecargoTR03": CRParametros(18) = Format(VRecargos(3, 2), "###,##0.00")
       TCRParametros(19) = "VRecargoTR04": CRParametros(19) = Format(VRecargos(4, 2), "###,##0.00")
       TCRParametros(20) = "VRecargoTR05": CRParametros(20) = Format(VRecargos(5, 2), "###,##0.00")
       TCRParametros(21) = "VRecargoTR06": CRParametros(21) = Format(VRecargos(6, 2), "###,##0.00")
       TCRParametros(22) = "VRecargoTotalTR": CRParametros(22) = Format(VRecargos(1, 2) + VRecargos(2, 2) + VRecargos(3, 2) + VRecargos(4, 2) + VRecargos(5, 2) + VRecargos(6, 2), "###,##0.00")
       '----- Totales de TRADICIONAL + PAGOS
       TCRParametros(23) = "VRecargoT01": CRParametros(23) = Format(VRecargos(1, 1) + VRecargos(1, 2), "###,##0.00")
       TCRParametros(24) = "VRecargoT02": CRParametros(24) = Format(VRecargos(2, 1) + VRecargos(2, 2), "###,##0.00")
       TCRParametros(25) = "VRecargoT03": CRParametros(25) = Format(VRecargos(3, 1) + VRecargos(3, 2), "###,##0.00")
       TCRParametros(26) = "VRecargoT04": CRParametros(26) = Format(VRecargos(4, 1) + VRecargos(4, 2), "###,##0.00")
       TCRParametros(27) = "VRecargoT05": CRParametros(27) = Format(VRecargos(5, 1) + VRecargos(5, 2), "###,##0.00")
       TCRParametros(28) = "VRecargoT06": CRParametros(28) = Format(VRecargos(6, 1) + VRecargos(6, 2), "###,##0.00")
       TCRParametros(29) = "VRecargoTotalT": CRParametros(29) = Format(VRecargos(1, 1) + VRecargos(2, 1) + VRecargos(3, 1) + VRecargos(4, 1) + VRecargos(5, 1) + VRecargos(6, 1) + VRecargos(1, 2) + VRecargos(2, 2) + VRecargos(3, 2) + VRecargos(4, 2) + VRecargos(5, 2) + VRecargos(6, 2), "###,##0.00")
    End If
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: " + NombreReporte
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Frame1.Enabled = True
    Frame2.Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    Usuario.Enabled = True
    CategoriaPrestamo.Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub TipoReporte_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Usuario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Usuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CargaUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'CORPORATIVO' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Usuario.Clear
       Usuario.AddItem "TODOS"
       While Not D1.EOF
             '----- Agrego Usuario
             Usuario.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Usuario.ListIndex = 0
    End If
End Sub
Private Sub CargaCategoriasPrestamos()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       CategoriaPrestamo.Clear
       CategoriaPrestamo.AddItem "TODAS"
       While Not D1.EOF
             '----- Agrego Categoría de Préstamo
             CategoriaPrestamo.AddItem Trim(D1!NombreCategoria)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       CategoriaPrestamo.ListIndex = 0
    End If
End Sub
Private Sub GeneraPrestamosNuevos()
    '********************************************
    '*                                          *
    '*     P R E S T A M O S    N U E V O S     *
    '*                                          *
    '********************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Préstamos Nuevos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, " & _
                 "SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                 "SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes, SICAEMovimientosCaja.FechaMovimiento, " & _
                 "SICAEMovimientosCaja.HoraMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "GROUP BY SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, " & _
                   "SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus, SICAEMovimientosCaja.Importe, " & _
                   "SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento " & _
          "HAVING SICAEMovimientosCaja.TipoMovimiento = 1 AND " & _
                 "SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                 "SICAEBoletas.Estatus <> 'CA' AND " & _
                 "SICAEBoletas.Estatus <> 'CN' AND " & _
                 "SICAEBoletas.Estatus <> 'CI' " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PRESTAMOS NUEVOS  ", Avance, Contador / Registros, True
             '----- Obtengo Capital e Interes Recuparado
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                VCapitalRecuperado = 0: VInteresCobrado = 0
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = D1!Importe: PValores(2) = D1!Interes: PValores(3) = VCapitalRecuperado: PValores(4) = VInteresCobrado: PValores(9) = 1: PValores(11) = D1!Importe + D1!Interes
                PValores(5) = 0: PValores(6) = 0: PValores(7) = 0: PValores(8) = 0: PValores(10) = 0: PValores(12) = 0
             Else
                '----- Tradicional
                VCapitalRecuperado = 0: VInteresCobrado = 0
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = 0: PValores(2) = 0: PValores(3) = 0: PValores(4) = 0: PValores(9) = 0: PValores(11) = 0
                PValores(5) = D1!Importe: PValores(6) = D1!Interes: PValores(7) = VCapitalRecuperado: PValores(8) = VInteresCobrado: PValores(10) = 1: PValores(12) = D1!Importe + D1!Interes
             End If
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, Cliente, CapitalPrestado, CapitalRecuperado, InteresPorCobrar, InteresCobrado, Estatus, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Descripcion07, NoPago) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", '" & VCliente & "', " & D1!Importe & ", " & VCapitalRecuperado & ", " & D1!Interes & ", " & VInteresCobrado & ", '" & D1!EstatusBoleta & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ", " & PValores(9) & ", " & PValores(10) & ", " & PValores(11) & ", " & PValores(12) & ", '" & D1!HoraMovimiento & "', " & D1!NoCliente & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraPrestamosNuevosRecuperacion()
    '********************************************************************************
    '*                                                                              *
    '*     P R E S T A M O S    N U E V O S    C O N    R E C U P E R A C I O N     *
    '*                                                                              *
    '********************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Préstamos Nuevos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes , SICAEMovimientosCaja.FechaMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "GROUP BY SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes, SICAEMovimientosCaja.FechaMovimiento " & _
          "HAVING SICAEMovimientosCaja.TipoMovimiento = 1 AND " & _
                 "SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                 "SICAEBoletas.Estatus <> 'CA' AND " & _
                 "SICAEBoletas.Estatus <> 'CN' AND " & _
                 "SICAEBoletas.Estatus <> 'CI' " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PRESTAMOS NUEVOS CON RECUPERACION  ", Avance, Contador / Registros, True
             '----- Obtengo Capital e Interes Recuparado
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                VCapitalRecuperado = 0: VInteresCobrado = 0
                Set D2 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & D1!folio & " AND Estatus IN ('PT', 'PC', 'LV', 'AC')"
                D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D2, "") = False Then
                   While Not D2.EOF
                         '----- Sumo Capital
                         VCapitalRecuperado = VCapitalRecuperado + D2!Capital
                         '----- Sumo Interes
                         If D2!Estatus = "PT" Then
                            VInteresCobrado = VInteresCobrado + D2!Interes
                         End If
                         '----- Siguiente Registro
                         D2.MoveNext
                   Wend
                End If
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = D1!Importe: PValores(2) = D1!Interes: PValores(3) = VCapitalRecuperado: PValores(4) = VInteresCobrado: PValores(9) = 1: PValores(11) = D1!Importe + D1!Interes
                PValores(5) = 0: PValores(6) = 0: PValores(7) = 0: PValores(8) = 0: PValores(10) = 0: PValores(12) = 0
             Else
                '----- Tradicional
                VCapitalRecuperado = 0: VInteresCobrado = 0
                Set D2 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & D1!folio & " AND Estatus IN ('RE', 'LI', 'AC', 'CF')"
                D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D2, "") = False Then
                   While Not D2.EOF
                         '----- Verifico Estatus
                         Select Case D2!Estatus
                                Case Is = "RE"
                                     VInteresCobrado = VInteresCobrado + D2!Interes
                                Case Is = "LI"
                                     VInteresCobrado = VInteresCobrado + D2!Interes
                                     VCapitalRecuperado = VCapitalRecuperado + D2!Capital
                                Case Is = "AC"
                                     VInteresCobrado = VInteresCobrado + D2!Interes
                                     VCapitalRecuperado = VCapitalRecuperado + D2!Capital
                                Case Is = "CF"
                                     VInteresCobrado = VInteresCobrado + D2!Interes
                                     VCapitalRecuperado = VCapitalRecuperado + D2!Capital
                         End Select
                         '----- Siguiente Registro
                         D2.MoveNext
                   Wend
                End If
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = 0: PValores(2) = 0: PValores(3) = 0: PValores(4) = 0: PValores(9) = 0: PValores(11) = 0
                PValores(5) = D1!Importe: PValores(6) = D1!Interes: PValores(7) = VCapitalRecuperado: PValores(8) = VInteresCobrado: PValores(10) = 1: PValores(12) = D1!Importe + D1!Interes
             End If
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, Cliente, CapitalPrestado, CapitalRecuperado, InteresPorCobrar, InteresCobrado, Estatus, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", '" & VCliente & "', " & D1!Importe & ", " & VCapitalRecuperado & ", " & D1!Interes & ", " & VInteresCobrado & ", '" & D1!EstatusBoleta & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ", " & PValores(9) & ", " & PValores(10) & ", " & PValores(11) & ", " & PValores(12) & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraPagos()
    '*********************
    '*                   *
    '*     P A G O S     *
    '*                   *
    '*********************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql3 = " AND SICAEPagosAcumulados.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql4 = " AND SICAEBoletasCanceladasVirtual.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql5 = " AND SICAEBoletasCambiateTradicional.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Inicializo Matriz de Valores
    For I = 1 To 25
        ValoresPASO(I, 1) = 0
        ValoresPASO(I, 2) = 0
    Next I
    '----- Pagos
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') " & Sql1 & Sql2
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.HoraMovimiento " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') " & Sql1 & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       VAjusteFinal = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS  ", Avance, Contador / Registros, True
             '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
             If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
             Else
                '----- Obtengo Capital e Interes Recuparado
                VCapitalRecuperado = 0: VInteresCobrado = 0
                If D1!EstatusPagoFijo = "PT" Then
                   VCapitalRecuperado = D1!Capital
                   VInteresCobrado = D1!InteresCapitalizado
                Else
                   VCapitalRecuperado = D1!Capital
                End If
                '----- Calculo Ajuste Final
                VAjusteFinal = D1!Importe - (VCapitalRecuperado + VInteresCobrado)
                '----- Obtengo Descripciones
                VUsuario = DameUsuario(D1!NoUsuario)
                VCategoria = DameNombreCategoria(D1!NoCategoria)
                VCliente = DameNombreCliente(D1!NoCliente)
                '----- Valido Descripciones Vacias
                If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
                If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
                If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
                '----- Inserto Datos en Buffer de Impresión
                Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, CapitalRecuperado, InteresCobrado, InteresPorCobrar, Fecha, FechaOrden, IVA, Estatus, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Descripcion07) " & _
                      "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", " & D1!NoPago & ", '" & VCliente & "', " & VCapitalRecuperado & ", " & VInteresCobrado & ", " & VAjusteFinal & ", '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!EstatusPagoFijo & "', 'PF', " & _
                      VCapitalRecuperado & ", " & VInteresCobrado & ", " & VCapitalRecuperado + VInteresCobrado & ", 1, 0, 0, 0, 0, '" & D1!HoraMovimiento & "')"
                SBUFFER.Execute (Sql)
                '----- Acumulo Valores Finales
                Select Case D1!EstatusPagoFijo
                       Case Is = "PT"
                            ValoresPASO(1, 1) = ValoresPASO(1, 1) + VCapitalRecuperado
                            ValoresPASO(1, 2) = ValoresPASO(1, 2) + VInteresCobrado
                       Case Is = "PC"
                            ValoresPASO(2, 1) = ValoresPASO(2, 1) + VCapitalRecuperado
                            ValoresPASO(2, 2) = ValoresPASO(2, 2) + VInteresCobrado
                       Case Is = "LV"
                            ValoresPASO(3, 1) = ValoresPASO(3, 1) + VCapitalRecuperado
                            ValoresPASO(3, 2) = ValoresPASO(3, 2) + VInteresCobrado
                       Case Is = "AC"
                            ValoresPASO(25, 1) = ValoresPASO(25, 1) + VCapitalRecuperado
                            ValoresPASO(25, 2) = ValoresPASO(25, 2) + VInteresCobrado
                End Select
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Almacenaje por Liquidación Total de PAGOS
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.Estatus, " & _
                 "SICAEBoletas.NoCliente, SICAEPagosAcumulados.NoUsuario, SICAEBoletas.NoCategoria , SICAEPagosAcumulados.TipoPago, " & _
                 "SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.HoraMovimiento " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEPagosAcumulados.TipoPago = 25 AND " & _
               "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql3 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PENALIZACION LIQUIDACION  ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, CapitalRecuperado, InteresCobrado, InteresPorCobrar, Fecha, FechaOrden, IVA, Estatus, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!FolioBoleta & ", 95, '" & VCliente & "', 0, " & D1!ImportePagado & ", 0, '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   D1!FechaMovimiento & "', " & IvaGLOBAL & ", 'PL', 'PF', 0, " & D1!ImportePagado & ", " & D1!ImportePagado & ", 1, 0, 0, 0, 0, '" & D1!HoraMovimiento & "')"
             SBUFFER.Execute (Sql)
             '----- Acumulo Valores Finales
             ValoresPASO(23, 2) = ValoresPASO(23, 2) + D1!ImportePagado
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Comisiones Proporcionales por ReEstructura de Préstamo
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.Estatus, " & _
                 "SICAEBoletas.NoCliente, SICAEPagosAcumulados.NoUsuario, SICAEBoletas.NoCategoria , SICAEPagosAcumulados.TipoPago, " & _
                 "SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.HoraMovimiento " & _
          "FROM SICAEPagosAcumulados " & _
          "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                "SICAEPagosAcumulados.TipoPago = 2 AND " & _
               "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql3 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "REESTRUCUTRA DE PRESTAMO  ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, CapitalRecuperado, InteresCobrado, InteresPorCobrar, Fecha, FechaOrden, IVA, Estatus, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!FolioBoleta & ", 99, '" & VCliente & "', 0, " & D1!ImportePagado & ", 0, '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   D1!FechaMovimiento & "', " & IvaGLOBAL & ", 'PP', 'PF', 0, " & D1!ImportePagado & ", " & D1!ImportePagado & ", 1, 0, 0, 0, 0, '" & D1!HoraMovimiento & "')"
             SBUFFER.Execute (Sql)
             '----- Acumulo Valores Finales
             ValoresPASO(4, 2) = ValoresPASO(4, 2) + D1!ImportePagado
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Comisiones Proporcionales por Cambio de Plan de Pago
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasCanceladasVirtual.NoSucursal, SICAEBoletasCanceladasVirtual.FolioCancelada, SICAEBoletasCanceladasVirtual.FechaCancelada, " & _
                 "SICAEBoletasCanceladasVirtual.HoraCancelada, SICAEBoletasCanceladasVirtual.FolioOriginal, SICAEBoletasCanceladasVirtual.FolioNuevo, " & _
                 "SICAEBoletasCanceladasVirtual.Prestamo, SICAEBoletasCanceladasVirtual.ComisionOriginal, SICAEBoletasCanceladasVirtual.ValorProporcional, " & _
                 "SICAEBoletasCanceladasVirtual.ComisionReal, SICAEBoletasCanceladasVirtual.NoUsuario, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                 "SICAEBoletasCanceladasVirtual.Estatus, SICAEBoletasCanceladasVirtual.HoraCancelada " & _
          "FROM SICAEBoletasCanceladasVirtual " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
               "(SICAEBoletasCanceladasVirtual.FechaCancelada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasCanceladasVirtual.FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql4 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CAMBIO PLAN DE PAGO  ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, CapitalRecuperado, InteresCobrado, InteresPorCobrar, Fecha, FechaOrden, IVA, Estatus, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!FolioOriginal & ", 98, '" & VCliente & "', 0, " & D1!ValorProporcional & ", 0, '" & Format(Mid(D1!FechaCancelada, 7, 2) + "/" + Mid(D1!FechaCancelada, 5, 2) + "/" + Mid(D1!FechaCancelada, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   D1!FechaCancelada & "', " & IvaGLOBAL & ", 'CP', 'PF', 0, " & D1!ValorProporcional & ", " & D1!ValorProporcional & ", 1, 0, 0, 0, 0, '" & D1!HoraCancelada & "')"
             SBUFFER.Execute (Sql)
             '----- Acumulo Valores Finales
             ValoresPASO(5, 2) = ValoresPASO(5, 2) + D1!ValorProporcional
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Comisiones Proporcionales por Cambiate a Plan Tradicional
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasCambiateTradicional.NoSucursal, SICAEBoletasCambiateTradicional.FolioCambiate, SICAEBoletasCambiateTradicional.FechaCambiate, " & _
                 "SICAEBoletasCambiateTradicional.HoraCambiate, SICAEBoletasCambiateTradicional.FolioBoleta, SICAEBoletasCambiateTradicional.PrestamoOriginal, " & _
                 "SICAEBoletasCambiateTradicional.ComisionOriginal, SICAEBoletasCambiateTradicional.PrestamoNuevo, SICAEBoletasCambiateTradicional.ComisionProporcional, " & _
                 "SICAEBoletasCambiateTradicional.ComisionReal, SICAEBoletasCambiateTradicional.NoUsuario, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                 "SICAEBoletasCambiateTradicional.Estatus, SICAEBoletasCambiateTradicional.HoraCambiate " & _
          "FROM SICAEBoletasCambiateTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
               "(SICAEBoletasCambiateTradicional.FechaCambiate >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasCambiateTradicional.FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql5 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CAMBIATE A TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, CapitalRecuperado, InteresCobrado, InteresPorCobrar, Fecha, FechaOrden, IVA, Estatus, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!FolioBoleta & ", 97, '" & VCliente & "', 0, " & D1!ComisionProporcional & ", 0, '" & Format(Mid(D1!FechaCambiate, 7, 2) + "/" + Mid(D1!FechaCambiate, 5, 2) + "/" + Mid(D1!FechaCambiate, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   D1!FechaCambiate & "', " & IvaGLOBAL & ", 'CT', 'PF', 0, " & D1!ComisionProporcional & ", " & D1!ComisionProporcional & ", 1, 0, 0, 0, 0, '" & D1!HoraCambiate & "')"
             SBUFFER.Execute (Sql)
             '----- Acumulo Valores Finales
             ValoresPASO(6, 2) = ValoresPASO(6, 2) + D1!ComisionProporcional
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Pagos Tradicionales
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Determino Valores
             Select Case D1!EstatusBoleta
                    Case Is = "RE"
                         PValores(5) = 0
                         PValores(6) = D1!Interes
                         PValores(7) = D1!Interes
                         ValoresPASO(7, 2) = ValoresPASO(7, 2) + D1!Interes
                    Case Is = "LI"
                         PValores(5) = D1!Capital
                         PValores(6) = D1!Interes
                         PValores(7) = D1!Capital + D1!Interes
                         ValoresPASO(8, 1) = ValoresPASO(8, 1) + D1!Capital
                         ValoresPASO(8, 2) = ValoresPASO(8, 2) + D1!Interes
                    Case Is = "AC"
                         PValores(5) = D1!Capital
                         PValores(6) = D1!Interes
                         PValores(7) = D1!Capital + D1!Interes
                         ValoresPASO(9, 1) = ValoresPASO(9, 1) + D1!Capital
                         ValoresPASO(9, 2) = ValoresPASO(9, 2) + D1!Interes
                    Case Is = "CF"
                         PValores(5) = D1!Capital
                         PValores(6) = D1!Interes
                         PValores(7) = D1!Capital + D1!Interes
                         ValoresPASO(10, 1) = ValoresPASO(10, 1) + D1!Capital
                         ValoresPASO(10, 2) = ValoresPASO(10, 2) + D1!Interes
             End Select
             '----- Cuento un Pagos
             PValores(8) = 1
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, CapitalRecuperado, InteresCobrado, Fecha, FechaOrden, IVA, Estatus, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", " & D1!NoPago & ", '" & VCliente & "', " & PValores(5) & ", " & PValores(6) & ", '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!EstatusBoleta & "', 'TR', 0, 0, 0, 0, " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ", '" & D1!HoraMovimiento & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Inserto Valores Acumulados
    SBUFFER.Execute ("DELETE FROM ReporteAcumuladosBUFFER")
    Sql = "INSERT INTO ReporteAcumuladosBUFFER(FValor01, FValor02, FValor03, FValor04, FValor05, FValor06, FValor07, FValor08, FValor09, FValor10, FValor11, FValor12, FValor13, FValor14, FValor15, FValor16, FValor17, FValor18, FValor19, FValor20, FValor33, FValor34, FValor35, FValor36, FValor37, FValor38, FValor39, FValor40, FValor41, FValor42, FValor43, FValor44, FValor45, FValor46, FValor47, FValor48, FValor49, FValor50) " & _
          "VALUES(" & ValoresPASO(1, 1) & ", " & ValoresPASO(1, 2) & ", " & ValoresPASO(2, 1) & ", " & ValoresPASO(2, 2) & ", " & ValoresPASO(3, 1) & ", " & ValoresPASO(3, 2) & ", " & ValoresPASO(4, 1) & ", " & ValoresPASO(4, 2) & ", " & ValoresPASO(5, 1) & ", " & ValoresPASO(5, 2) & ", " & _
          ValoresPASO(6, 1) & ", " & ValoresPASO(6, 2) & ", " & ValoresPASO(7, 1) & ", " & ValoresPASO(7, 2) & ", " & ValoresPASO(8, 1) & ", " & ValoresPASO(8, 2) & ", " & ValoresPASO(9, 1) & ", " & ValoresPASO(9, 2) & ", " & ValoresPASO(10, 1) & ", " & ValoresPASO(10, 2) & ", " & ValoresPASO(17, 1) & ", " & ValoresPASO(17, 2) & ", " & ValoresPASO(18, 1) & ", " & ValoresPASO(18, 2) & ", " & ValoresPASO(19, 1) & ", " & ValoresPASO(19, 2) & ", " & ValoresPASO(20, 1) & ", " & ValoresPASO(20, 2) & ", " & ValoresPASO(21, 1) & ", " & ValoresPASO(21, 2) & ", " & ValoresPASO(22, 1) & ", " & ValoresPASO(22, 2) & ", " & ValoresPASO(23, 1) & ", " & ValoresPASO(23, 2) & ", " & ValoresPASO(24, 1) & ", " & ValoresPASO(24, 2) & ", " & ValoresPASO(25, 1) & ", " & ValoresPASO(25, 2) & ")"
    SBUFFER.Execute (Sql)
End Sub
Private Sub GeneraBoletasExtemporaneas()
    '*********************************************
    '*                                           *
    '*     BOLETAS EXTEMPORANEAS LIQUIDADAS      *
    '*                                           *
    '*********************************************
    '----- Cargo Letreros
    CargaParametrosReporte
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEBoletas.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Boletas Extemporáneas Liquidadas
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "EstatusExtemporanea = 'LE' AND " & _
               "(FechaExtemporanea >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaExtemporanea <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       VPrestamoPF = 0: VComisionPF = 0: VBonificacionPF = 0
       VPrestamoTR = 0: VComisionTR = 0: VBonificacionTR = 0
       VPrestamoCOM = 0: VComisionCOM = 0: VBonificacionCOM = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "BOLETAS EXTEMPORANEAS LIQUIDADAS  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 30: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(D1!NoSucursal, D1!folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 70)
             '----- Obtengo Tipo de Prestamo
             VTipoPrestamo = IIf(D1!TipoPrestamo = "PF", "PAGOS", "TRADICIONAL")
             '----- Obtengo Nombre de Categoría
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             '----- Guardo Kilatejes
             Select Case D1!NoCategoria
                    Case Is = 1
                         VValores(1) = D1!Valor01
                         VValores(2) = D1!Valor02
                         VValores(3) = D1!Valor03
                         VValores(4) = D1!Valor04
                         VValores(5) = D1!Valor05
                         VValores(6) = D1!Valor06
                         VValores(7) = D1!Valor07
                         VValores(16) = D1!Valor08 * 1.7
                         VValores(17) = D1!Valor09 * 2.1
                         VValores(18) = D1!Valor10 * 4.1
                         VValores(19) = D1!Valor11 * 8.3
                         VValores(20) = D1!Valor12 * 16.6
                         VValores(21) = D1!Valor13 * 41.6
                    Case Is = 2
                         VValores(2) = D1!Valor01
                         VValores(3) = D1!Valor02
                         VValores(4) = D1!Valor03
                         VValores(8) = D1!Valor04
                         VValores(9) = D1!Valor05
                         VValores(10) = D1!Valor06
                    Case Is = 3
                         VValores(11) = D1!Valor01
                         VValores(12) = D1!Valor02
                         VValores(13) = D1!Valor03
                         VValores(14) = D1!Valor04
                         VValores(15) = D1!Valor05
                    Case Is = 7
                         VValores(22) = D1!Valor01
                         VValores(23) = D1!Valor02
                         VValores(24) = D1!Valor03
                         VValores(25) = D1!Valor04
                         VValores(26) = D1!Valor05
                         VValores(27) = D1!Valor06
             End Select
             '----- Obtengo Bonificaciones de Comisiones por LIQUIDACION TOTAL
             VBonificaciones = 0
             If D1!TipoPrestamo = "PF" Then
                VBonificaciones = DameBonificacionesComisionesLiquidacionTotal(NoSucursalGLOBAL, D1!folio)
             End If
             '----- Sumarizo por Tipo de Sistema de PRESTAMO
             If D1!TipoPrestamo = "PF" Then
                '----- P A G O S
                VPrestamoPF = VPrestamoPF + D1!LiquidacionCapitalExtemporanea
                VComisionPF = VComisionPF + D1!LiquidacionComisionExtemporanea
                VBonificacionPF = VBonificacionPF + VBonificaciones
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo <> 1 Then
                '----- T R A D I C I O N A L
                VPrestamoTR = VPrestamoTR + D1!LiquidacionCapitalExtemporanea
                VComisionTR = VComisionTR + D1!LiquidacionComisionExtemporanea
                VBonificacionTR = VBonificacionTR + VBonificaciones
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo = 1 Then
                '----- C O M P R A S
                VPrestamoCOM = VPrestamoCOM + D1!LiquidacionCapitalExtemporanea
                VComisionCOM = VComisionCOM + D1!LiquidacionComisionExtemporanea
                VBonificacionCOM = VBonificacionCOM + VBonificaciones
             End If
             '----- Inserto Folios Posibles para Liquidar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, Valor22, Valor23, Valor24, Valor25, Valor26, Valor27, Categoria, TipoPrestamo, InteresCobrado) " & _
                   "VALUES(" & D1!folio & ", '" & Trim(VCliente) & "', '" & VDescripcion & "', " & D1!LiquidacionCapitalExtemporanea & ", " & D1!LiquidacionComisionExtemporanea & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & _
                   VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", " & VValores(22) & ", " & VValores(23) & ", " & VValores(24) & ", " & VValores(25) & ", " & _
                   VValores(26) & ", " & VValores(27) & ", '" & VCategoria & "', '" & D1!TipoPrestamo & "', " & VBonificaciones & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Inserto Valores Acumulados
    SBUFFER.Execute ("DELETE FROM ReporteAcumuladosBUFFER")
    Sql = "INSERT INTO ReporteAcumuladosBUFFER(FValor01, FValor02, FValor03, FValor04, FValor05, FValor06, FValor07, FValor08, FValor09) " & _
          "VALUES(" & VPrestamoPF & ", " & VComisionPF & ", " & VBonificacionPF & ", " & VPrestamoTR & ", " & VComisionTR & ", " & VBonificacionTR & ", " & _
          VPrestamoCOM & ", " & VComisionCOM & ", " & VBonificacionCOM & ")"
    SBUFFER.Execute (Sql)
End Sub
Private Sub GeneraPagosAlmacenaje()
    '********************************************
    '*                                          *
    '*     P A G O S    A L M A C E N A J E     *
    '*                                          *
    '********************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Inicializo Matriz de Valores
    For I = 1 To 26
        ValoresPASO(I, 1) = 0
        ValoresPASO(I, 2) = 0
    Next I
    '***********************
    '*                     *
    '*      P A G O S      *
    '*                     *
    '***********************
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento,SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, " & _
                    "SICAEPagosFijos.PInteresDividido, SICAEPagosFijos.PIvaInteres, SICAEBoletas.TipoPrestamo " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') " & Sql1 & Sql2
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, " & _
                    "SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe, " & _
                    "SICAEMovimientosCaja.IvaIC, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus, SICAEMovimientosCaja.Folio, " & _
                    "SICAEMovimientosCaja.NoPago, SICAEPagosFijos.Estatus AS EstatusPagoFijo, SICAEBoletas.Estatus AS EstatusBoleta, " & _
                    "SICAEMovimientosCaja.FechaMovimiento,SICAEPagosFijos.PAlmacenaje, SICAEPagosFijos.PAdministracion, SICAEPagosFijos.PCustodia, " & _
                    "SICAEPagosFijos.PInteresDividido, SICAEPagosFijos.PIvaInteres, SICAEBoletas.TipoPrestamo " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEPagosFijos.Estatus IN ('PT', 'PC', 'LV', 'AC') " & Sql1 & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       VAjusteFinal = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS  ", Avance, Contador / Registros, True
             '----- Valido Estatus de Cambiate a Tradicional que no debe de ir
             If D1!EstatusBoleta = "FC" And D1!EstatusPagoFijo = "PC" Then
             Else
                '----- Obtengo Capital e Interes Recuparado
                VCapitalRecuperado = 0: VInteresAlmacenaje = 0: VInteresAdministracion = 0: VInteresCustodia = 0: VInteresInteresDividido = 0: VInteresIvaInteres = 0
                If D1!EstatusPagoFijo = "PT" Then
                   VCapitalRecuperado = D1!Capital
                   VInteresAlmacenaje = D1!PAlmacenaje
                   VInteresAdministracion = D1!PAdministracion
                   VInteresCustodia = D1!PCustodia
                   VInteresInteresDividido = D1!PInteresDividido
                   VInteresIvaInteres = D1!PIvaInteres
                Else
                   VCapitalRecuperado = D1!Capital
                   If D1!EstatusBoleta = "FA" And D1!EstatusPagoFijo = "PC" Then
                      VInteresAlmacenaje = D1!PAlmacenaje
                   End If
                End If
                '----- Calculo Ajuste Final
                VAjusteFinal = D1!Importe - (VCapitalRecuperado + (VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres))
                '----- Caclulo Total
                VTotal = VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
                '----- Obtengo Descripciones
                VUsuario = DameUsuario(D1!NoUsuario)
                VCategoria = DameNombreCategoria(D1!NoCategoria)
                VCliente = DameNombreCliente(D1!NoCliente)
                '----- Valido Descripciones Vacias
                If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
                If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
                If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
                '----- Inserto Pagos
                Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, Fecha, FechaOrden, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Motivo) " & _
                      "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", " & D1!NoPago & ", '" & VCliente & "', '" & _
                      Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & _
                      VCapitalRecuperado & ", " & VInteresAlmacenaje & ", " & VInteresAdministracion & ", " & VInteresCustodia & ", " & VInteresInteresDividido & ", " & VInteresIvaInteres & ", " & _
                      VTotal & ", '" & D1!TipoPrestamo & "')"
                SBUFFER.Execute (Sql)
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '***********************************
    '*                                 *
    '*      T R A D I C I O N A L      *
    '*                                 *
    '***********************************
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, " & _
                    "SICAEBoletas.Custodia, SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, " & _
                    "SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEBoletasTradicional.Almacenaje, SICAEBoletasTradicional.Administracion, " & _
                    "SICAEBoletasTradicional.Custodia, SICAEBoletasTradicional.InteresDividido, SICAEBoletasTradicional.IvaInteres, " & _
                    "SICAEMovimientosCaja.TipoMovimiento " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3,4,5,6) AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             VFecha = Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy")
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Determino Posible Bonificación
             LBonificacion = ""
             If D1!TipoMovimiento = 3 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR REFRENDO"
             End If
             If D1!TipoMovimiento = 4 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION"
             End If
             If D1!TipoMovimiento = 5 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL"
             End If
             If D1!TipoMovimiento = 6 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS"
             End If
             '----- Verifico si Hay Bonificación
             VBonificacion = DameBonificacionesTradicional(NoSucursalGLOBAL, D1!folio, D1!FechaMovimiento, "TR", LBonificacion)
             '----- Caclulo Total
             If VBonificacion = 0 Then
                '----- SIN BONIFICACION
                VInteresAlmacenaje = D1!Almacenaje
                VInteresAdministracion = D1!Administracion
                VInteresCustodia = D1!Custodia
                VInteresInteresDividido = D1!InteresDividido
                VInteresIvaInteres = D1!IvaInteres
             Else
                '----- CON BONIFICACION
                PBonificacion = Val(Format((VBonificacion / (D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres)), "000000000000000.00"))
                VBInteresAdministracion = Val(Format(D1!Administracion * PBonificacion, "000000000000000.00"))
                VBInteresCustodia = Val(Format(D1!Custodia * PBonificacion, "000000000000000.00"))
                VBInteresInteresDividido = Val(Format(D1!InteresDividido * PBonificacion, "000000000000000.00"))
                VBInteresIvaInteres = Val(Format(D1!IvaInteres * PBonificacion, "000000000000000.00"))
                '----- Ajusto CENTAVOS
                VAjuste = Val(Format(Val(Format(VBInteresAdministracion + VBInteresCustodia + VBInteresInteresDividido + VBInteresIvaInteres, "000000000000000.00")) - _
                          Val(Format(VBonificacion, "000000000000000.00")), "00000000000000.00"))
                VBInteresInteresDividido = VBInteresInteresDividido - VAjuste
                '----- Resto Bonificación
                VInteresAlmacenaje = Val(Format(D1!Almacenaje, "000000000000000.00"))
                VInteresAdministracion = Val(Format(D1!Administracion - VBInteresAdministracion, "000000000000000.00"))
                VInteresCustodia = Val(Format(D1!Custodia - VBInteresCustodia, "000000000000000.00"))
                VInteresInteresDividido = Val(Format(D1!InteresDividido - VBInteresInteresDividido, "000000000000000.00"))
                VInteresIvaInteres = Val(Format(D1!IvaInteres - VBInteresIvaInteres, "000000000000000.00"))
             End If
             '----- Calculo Pago Total
             VTotal = VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
             '----- Inserto Pagos
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, NoPago, Cliente, Fecha, FechaOrden, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Motivo) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", " & D1!NoPago & ", '" & VCliente & "', '" & VFecha & "', '" & D1!FechaMovimiento & "', " & D1!Capital & ", " & _
                   VInteresAlmacenaje & ", " & VInteresAdministracion & ", " & VInteresCustodia & ", " & VInteresInteresDividido & ", " & VInteresIvaInteres & ", " & VTotal & ", '" & D1!TipoPrestamo & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraPagosCancelados()
    '*********************************************
    '*                                           *
    '*     P A G O S    C A N C E L A D O S      *
    '*                                           *
    '*********************************************
    '----- Pagos Cancelados
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEPagosCancelados " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS CANCELADOS  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReportePagosCanceladosBUFFER(NoCancelacion, Fecha, FechaOrden, Hora, TipoPrestamo, FolioBoleta, NoPago, Cliente, Usuario, Motivo, TipoCancelacion, EstatusBoleta, EstatusRefrendo) " & _
                   "VALUES(" & D1!NoCancelacion & ", '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', '" & D1!HoraCancelacion & "', '" & D1!TipoPrestamo & "', " & _
                   D1!FolioBoleta & ", " & D1!NoPago & ", '" & D1!Cliente & "', '" & DameUsuario(D1!NoUsuarioCancelacion) & "', '" & D1!MotivoCancelacion & "', '" & D1!TipoCancelacion & "', '" & D1!EstatusBoleta & "', '" & D1!EstatusRefrendo & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraPrestamosDelDia()
    '***********************************************
    '*                                             *
    '*     P R E S T A M O S    D E L    D I A     *
    '*                                             *
    '***********************************************
    Dim SwPrestamo As Boolean
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEBoletas.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Préstamos Del Día
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                                           "NoCategoria IN (1, 2, 3) AND " & _
                                           "Estatus <> 'CA' AND " & _
                                           "Estatus <> 'CN' AND " & _
                                           "Estatus <> 'CI' " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PRESTAMOS DEL DIA  ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 60)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             SwPrestamo = False
             VPagos = DameNumeroPagos(D1!NoCliente, VCliente)
             VAdjudicacion = DameProcentajeAdjudicacion(D1!NoCliente, VCliente)
             '----- Verifico 8 Kilates
             If D1!Valor01 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '" & D1!Descripcion01 & "', 1, '8K', " & D1!Valor01 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo01 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 10 Kilates
             If D1!Valor02 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '" & D1!Descripcion02 & "', 2, '10K', " & D1!Valor02 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo02 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 14 Kilates
             If D1!Valor03 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '" & D1!Descripcion03 & "', 3, '14K', " & D1!Valor03 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo03 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 18 Kilates
             If D1!Valor04 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '" & D1!Descripcion04 & "', 4, '18K', " & D1!Valor04 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo04 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 21 Kilates
             If D1!Valor05 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '" & D1!Descripcion05 & "', 5, '21K', " & D1!Valor05 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo05 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico ORO FINO
             If D1!Valor06 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '" & D1!Descripcion06 & "', 6, 'ORO FINO', " & D1!Valor06 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo06 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico MEDALLA
             If D1!Valor07 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '" & D1!Descripcion07 & "', 7, 'MEDALLA', " & D1!Valor07 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo07 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 2 PESOS ORO
             If D1!Valor08 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '2 PESOS ORO', 8, '2 PESOS ORO', " & D1!Valor08 * 1.7 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo08 / 1.7 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 2.5 PESOS ORO
             If D1!Valor09 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '2.5 PESOS ORO', 9, '2.5 PESOS ORO', " & D1!Valor09 * 2.1 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo09 / 2.1 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 5 PESOS ORO
             If D1!Valor10 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '5 PESOS ORO', 10, '5 PESOS ORO', " & D1!Valor10 * 4.1 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo10 / 4.1 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 10 PESOS ORO
             If D1!Valor11 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '10 PESOS ORO', 11, '10 PESOS ORO', " & D1!Valor11 * 8.3 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo11 / 8.3 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 20 PESOS ORO
             If D1!Valor12 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '20 PESOS ORO', 12, '20 PESOS ORO', " & D1!Valor12 * 16.6 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo12 / 16.6 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Verifico 50 PESOS ORO
             If D1!Valor13 <> 0 Then
                Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Estatus, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Valor03, Prestamo, Valor01, CapitalPrestado, Valor04, Valor05, Valor06, NombreUsuario) " & _
                      "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', '" & D1!TipoPrestamo & "', " & D1!folio & ", '" & VCliente & "', '" & D1!NoBolsa & "', '50 PESOS ORO', 13, '50 PESOS ORO', " & D1!Valor13 * 41.6 & ",  " & D1!Prestamo & ", " & _
                      IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & D1!Costo13 / 41.6 & ", " & D1!PInteres & ", " & IIf(SwPrestamo = False, VPagos, 0) & ", " & IIf(SwPrestamo = False, VAdjudicacion, 0) & ", '" & VUsuario & "')"
                SBUFFER.Execute (Sql)
                If SwPrestamo = False Then SwPrestamo = True
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentasOroPlataPesos()
    '***********************************************************************
    '*                                                                     *
    '*     C O M P R A    D E    O R O    Y    P L A T A     P E S O S     *
    '*                                                                     *
    '***********************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Venta de Oro Pesos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes , SICAEMovimientosCaja.FechaMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "GROUP BY SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes, SICAEMovimientosCaja.FechaMovimiento, SICAEBoletas.Periodo " & _
          "HAVING SICAEMovimientosCaja.TipoMovimiento = 1 AND " & _
                 "SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                 "SICAEBoletas.Estatus <> 'CA' AND " & _
                 "SICAEBoletas.Estatus <> 'CN' AND " & _
                 "SICAEBoletas.Estatus <> 'CI' AND " & _
                 "SICAEBoletas.Periodo = 1 AND " & _
                 "SICAEBoletas.NoCategoria IN (1, 7) AND " & _
                 "SICAEBoletas.TipoPrestamo = 'TR' " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE ORO Y PLATA PESOS  ", Avance, Contador / Registros, True
             '----- Obtengo Capital e Interes Recuparado
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                VCapitalRecuperado = 0: VInteresCobrado = 0
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = D1!Importe: PValores(2) = D1!Interes: PValores(3) = VCapitalRecuperado: PValores(4) = VInteresCobrado: PValores(9) = 1: PValores(11) = D1!Importe + D1!Interes
                PValores(5) = 0: PValores(6) = 0: PValores(7) = 0: PValores(8) = 0: PValores(10) = 0: PValores(12) = 0
             Else
                '----- Tradicional
                VCapitalRecuperado = 0: VInteresCobrado = 0
                '----- Almaceno Datos para separar Pagos de Tradicional
                PValores(1) = 0: PValores(2) = 0: PValores(3) = 0: PValores(4) = 0: PValores(9) = 0: PValores(11) = 0
                PValores(5) = D1!Importe: PValores(6) = D1!Interes: PValores(7) = VCapitalRecuperado: PValores(8) = VInteresCobrado: PValores(10) = 1: PValores(12) = D1!Importe + D1!Interes
             End If
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, Cliente, CapitalPrestado, CapitalRecuperado, InteresPorCobrar, InteresCobrado, Estatus, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", '" & VCliente & "', " & D1!Importe & ", " & VCapitalRecuperado & ", " & D1!Interes & ", " & VInteresCobrado & ", '" & D1!EstatusBoleta & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ", " & PValores(9) & ", " & PValores(10) & ", " & PValores(11) & ", " & PValores(12) & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentasOroGramos()
    '******************************************************
    '*                                                    *
    '*     C O M P R A    D E    O R O    G R A M O S     *
    '*                                                    *
    '******************************************************
    '----- Cargo Letreros
    CargaParametrosReporte
    '----- Selecciono Datos
    Set D0 = New ADODB.Recordset
    '----- Venta de Oro Gramos
    Sql = "SELECT * FROM SICAEBoletas WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "SICAEBoletas.Estatus <> 'CA' AND " & _
                                           "SICAEBoletas.Estatus <> 'CN' AND " & _
                                           "SICAEBoletas.Estatus <> 'CI' AND " & _
                                           "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                                           "SICAEBoletas.Periodo = 1 AND " & _
                                           "SICAEBoletas.NoCategoria IN (1) AND " & _
                                          "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                                           "ORDER BY SICAEBoletas.Folio"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE ORO GRAMOS  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 25: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D0!folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
             '----- Obtengo Fecha de Boleta
             VFecha = Format(Mid(D0!FechaBoleta, 7, 2) + "/" + Mid(D0!FechaBoleta, 5, 2) + "/" + Mid(D0!FechaBoleta, 1, 4), "dd-mmm-yyyy")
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
             End Select
             '----- Inserto Folios Posibles para Adjudicar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, DiasVencidos, FechaVencimiento, DFechaVencimiento, TipoPrestamo) " & _
                   "VALUES(" & D0!folio & ", '" & VCliente & "', '" & VDescripcion & "', " & D0!Prestamo & ", " & D0!Interes & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", 1, '" & D0!FechaBoleta & "', '" & VFecha & "', '" & D0!Estatus & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentasPlataGramos()
    '**********************************************************
    '*                                                        *
    '*     C O M P R A    D E    P L A T A    G R A M O S     *
    '*                                                        *
    '**********************************************************
    '----- Cargo Letreros
    CargaParametrosReporte
    '----- Selecciono Datos
    Set D0 = New ADODB.Recordset
    '----- Venta de Oro Gramos
    Sql = "SELECT * FROM SICAEBoletas WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "SICAEBoletas.Estatus <> 'CA' AND " & _
                                           "SICAEBoletas.Estatus <> 'CN' AND " & _
                                           "SICAEBoletas.Estatus <> 'CI' AND " & _
                                           "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                                           "SICAEBoletas.Periodo = 1 AND " & _
                                           "SICAEBoletas.NoCategoria IN (7) AND " & _
                                          "(SICAEBoletas.FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "SICAEBoletas.FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & _
                                           "ORDER BY SICAEBoletas.Folio"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE PLATA GRAMOS  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 25: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D0!folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
             '----- Obtengo Fecha de Boleta
             VFecha = Format(Mid(D0!FechaBoleta, 7, 2) + "/" + Mid(D0!FechaBoleta, 5, 2) + "/" + Mid(D0!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             '----- Guardo Kilatejes
             Select Case D0!NoCategoria
                    Case Is = 7
                         VValores(1) = D0!Valor01
                         VValores(2) = D0!Valor02
                         VValores(3) = D0!Valor03
                         VValores(4) = D0!Valor04
                         VValores(5) = D0!Valor05
                         VValores(6) = D0!Valor06
             End Select
             '----- Inserto Folios Posibles para Adjudicar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, DiasVencidos, FechaVencimiento, DFechaVencimiento, TipoPrestamo) " & _
                   "VALUES(" & D0!folio & ", '" & VCliente & "', '" & VDescripcion & "', " & D0!Prestamo & ", " & D0!Interes & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", 1, '" & D0!FechaBoleta & "', '" & VFecha & "', '" & D0!Estatus & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentasOroVigente()
    '********************************************************
    '*                                                      *
    '*     C O M P R A    D E    O R O    V I G E N T E     *
    '*                                                      *
    '********************************************************
    '----- Cargo Letreros
    CargaParametrosReporte
    '----- Selecciono Datos
    Set D0 = New ADODB.Recordset
    '----- Venta de Oro Gramos
    Sql = "SELECT * FROM SICAEBoletas WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "SICAEBoletas.Estatus = 'PE' AND " & _
                                           "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                                           "SICAEBoletas.Periodo = 1 AND " & _
                                           "SICAEBoletas.NoCategoria = 1 " & _
                                           "ORDER BY SICAEBoletas.Folio"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE ORO VIGENTE  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 25: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D0!folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
             '----- Obtengo Fecha de Boleta
             VFecha = Format(Mid(D0!FechaBoleta, 7, 2) + "/" + Mid(D0!FechaBoleta, 5, 2) + "/" + Mid(D0!FechaBoleta, 1, 4), "dd-mmm-yyyy")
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
             End Select
             '----- Inserto Folios Posibles para Adjudicar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, DiasVencidos, FechaVencimiento, DFechaVencimiento, TipoPrestamo) " & _
                   "VALUES(" & D0!folio & ", '" & VCliente & "', '" & VDescripcion & "', " & D0!Prestamo & ", " & D0!Interes & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", 1, '" & D0!FechaBoleta & "', '" & VFecha & "', '" & D0!Estatus & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentasPlataVigente()
    '************************************************************
    '*                                                          *
    '*     C O M P R A    D E    P L A T A    V I G E N T E     *
    '*                                                          *
    '************************************************************
    '----- Cargo Letreros
    CargaParametrosReporte
    '----- Selecciono Datos
    Set D0 = New ADODB.Recordset
    '----- Venta de Oro Gramos
    Sql = "SELECT * FROM SICAEBoletas WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "SICAEBoletas.Estatus = 'PE' AND " & _
                                           "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                                           "SICAEBoletas.Periodo = 1 AND " & _
                                           "SICAEBoletas.NoCategoria = 7 " & _
                                           "ORDER BY SICAEBoletas.Folio"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE PLATA VIGENTE  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 25: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D0!folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
             '----- Obtengo Fecha de Boleta
             VFecha = Format(Mid(D0!FechaBoleta, 7, 2) + "/" + Mid(D0!FechaBoleta, 5, 2) + "/" + Mid(D0!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             '----- Guardo Kilatejes
             Select Case D0!NoCategoria
                    Case Is = 7
                         VValores(1) = D0!Valor01
                         VValores(2) = D0!Valor02
                         VValores(3) = D0!Valor03
                         VValores(4) = D0!Valor04
                         VValores(5) = D0!Valor05
                         VValores(6) = D0!Valor06
             End Select
             '----- Inserto Folios Posibles para Adjudicar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, DiasVencidos, FechaVencimiento, DFechaVencimiento, TipoPrestamo) " & _
                   "VALUES(" & D0!folio & ", '" & VCliente & "', '" & VDescripcion & "', " & D0!Prestamo & ", " & D0!Interes & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", 1, '" & D0!FechaBoleta & "', '" & VFecha & "', '" & D0!Estatus & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCompraOroPlataDetalle()
    '**************************************************************************
    '*                                                                        *
    '*     C O M P R A    D E    O R O    Y    P L A T A    D E T A L L E     *
    '*                                                                        *
    '**************************************************************************
    Dim SwPrestamo As Boolean
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Venta de Oro Pesos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                                           "Estatus <> 'CA' AND " & _
                                           "Estatus <> 'CN' AND " & _
                                           "Estatus <> 'CI' AND " & _
                                           "Periodo = 1 AND " & _
                                           "NoCategoria IN (1,7) AND " & _
                                           "TipoPrestamo = 'TR' " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE ORO Y PLATA DETALLE    ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             SwPrestamo = False
             VFactor = 0
             If D1!NoCategoria = 1 Then
                '*****************
                '*               *
                '*     O R O     *
                '*               *
                '*****************
                '----- Verifico 8 Kilates
                If D1!Valor01 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion01 & "', 1, '8K', " & D1!Valor01 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo01 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 Kilates
                If D1!Valor02 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion02 & "', 2, '10K', " & D1!Valor02 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo02 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 14 Kilates
                If D1!Valor03 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion03 & "', 3, '14K', " & D1!Valor03 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo03 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 18 Kilates
                If D1!Valor04 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion04 & "', 4, '18K', " & D1!Valor04 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo04 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 21 Kilates
                If D1!Valor05 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion05 & "', 5, '21K', " & D1!Valor05 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo05 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico ORO FINO
                If D1!Valor06 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion06 & "', 6, 'ORO FINO', " & D1!Valor06 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo06 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico MEDALLA
                If D1!Valor07 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion07 & "', 7, 'MEDALLA', " & D1!Valor07 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo07 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2 PESOS ORO
                If D1!Valor08 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '2 PESOS ORO', 8, '2 PESOS ORO', " & D1!Valor08 * 1.7 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo08 / 1.7 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2.5 PESOS ORO
                If D1!Valor09 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '2.5 PESOS ORO', 9, '2.5 PESOS ORO', " & D1!Valor09 * 2.1 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo09 / 2.1 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 5 PESOS ORO
                If D1!Valor10 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '5 PESOS ORO', 10, '5 PESOS ORO', " & D1!Valor10 * 4.1 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo10 / 4.1 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 PESOS ORO
                If D1!Valor11 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '10 PESOS ORO', 11, '10 PESOS ORO', " & D1!Valor11 * 8.3 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo11 / 8.3 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 20 PESOS ORO
                If D1!Valor12 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '20 PESOS ORO', 12, '20 PESOS ORO', " & D1!Valor12 * 16.6 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo12 / 16.6 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 50 PESOS ORO
                If D1!Valor13 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '50 PESOS ORO', 13, '50 PESOS ORO', " & D1!Valor13 * 41.6 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo13 / 41.6 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
             Else
                '*********************
                '*                   *
                '*     P L A T A     *
                '*                   *
                '*********************
                '----- Verifico Ley 500
                If D1!Valor01 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion01 & "', 20, 'LEY 500', " & D1!Valor01 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo01 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 720
                If D1!Valor02 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion02 & "', 21, 'LEY 720', " & D1!Valor02 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo02 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 900
                If D1!Valor03 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion03 & "', 22, 'LEY 900', " & D1!Valor03 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo03 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 925
                If D1!Valor04 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion04 & "', 23, 'LEY 925', " & D1!Valor04 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo04 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 999
                If D1!Valor05 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion05 & "', 24, 'LEY 999', " & D1!Valor05 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo05 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Joyería 925
                If D1!Valor06 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Descripcion02, NoPago, Autorizo, CapitalPrestado, CapitalRecuperado, Prestamo, NombreUsuario, InteresPorCobrar, IVA, InteresNUEVO) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & D1!Descripcion06 & "', 25, 'JOYERIA 925', " & D1!Valor06 & ", 0, " & D1!Prestamo & ", '" & VUsuario & "', " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & VFactor & ", " & D1!Costo06 & ")"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraPrestamoOroPlataDetalle()
    '********************************************************************************
    '*                                                                              *
    '*     P R E S T A M O S    D E    O R O    Y    P L A T A    D E T A L L E     *
    '*                                                                              *
    '********************************************************************************
    Dim SwPrestamo As Boolean
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Venta de Oro Pesos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                                           "Estatus <> 'CA' AND " & _
                                           "Estatus <> 'CN' AND " & _
                                           "Estatus <> 'CI' AND " & _
                                           "NoCategoria IN (1,2,3,7) AND " & _
                                           "Periodo <> 1" & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PRESTAMOS DE ORO Y PLATA DETALLE    ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 60)
             VTipoCliente = DameClasificacionCliente(DameNumeroClasificacionCliente(D1!NoCliente))
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             SwPrestamo = False
             If D1!NoCategoria = 1 Or D1!NoCategoria = 2 Or D1!NoCategoria = 3 Then
                '*****************
                '*               *
                '*     O R O     *
                '*               *
                '*****************
                '----- Verifico 8 Kilates
                If D1!Valor01 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion01 & "', 1, '8K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor01 & ", " & D1!Costo01 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 Kilates
                If D1!Valor02 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion02 & "', 2, '10K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor02 & ", " & D1!Costo02 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 14 Kilates
                If D1!Valor03 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion03 & "', 3, '14K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor03 & ", " & D1!Costo03 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 18 Kilates
                If D1!Valor04 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion04 & "', 4, '18K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor04 & ", " & D1!Costo04 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 21 Kilates
                If D1!Valor05 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion05 & "', 5, '21K', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor05 & ", " & D1!Costo05 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico ORO FINO
                If D1!Valor06 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion06 & "', 6, 'ORO FINO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor06 & ", " & D1!Costo06 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico MEDALLA
                If D1!Valor07 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion07 & "', 7, 'MEDALLA', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor07 & ", " & D1!Costo07 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2 PESOS ORO
                If D1!Valor08 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '2 PESOS ORO', 8, '2 PESOS ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor08 * 1.7 & ", " & D1!Costo08 / 1.7 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2.5 PESOS ORO
                If D1!Valor09 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '2.5 PESOS ORO', 9, '2.5 PESOS ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor09 * 2.1 & ", " & D1!Costo09 / 2.1 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 5 PESOS ORO
                If D1!Valor10 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '5 PESOS ORO', 10, '5 PESOS ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor10 * 4.1 & ", " & D1!Costo10 / 4.1 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 PESOS ORO
                If D1!Valor11 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '10 PESOS ORO', 11, '10 PESOS ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor11 * 8.3 & ", " & D1!Costo11 / 8.3 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 20 PESOS ORO
                If D1!Valor12 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '20 PESOS ORO', 12, '20 PESOS ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor12 * 16.6 & ", " & D1!Costo12 / 16.6 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 50 PESOS ORO
                If D1!Valor13 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '50 PESOS ORO', 13, '50 PESOS ORO', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor13 * 41.6 & ", " & D1!Costo13 / 41.6 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
             Else
                '*********************
                '*                   *
                '*     P L A T A     *
                '*                   *
                '*********************
                '----- Verifico Ley 500
                If D1!Valor01 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion01 & "', 20, 'LEY 500', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor01 & ", " & D1!Costo01 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 720
                If D1!Valor02 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion02 & "', 21, 'LEY 720', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor02 & ", " & D1!Costo02 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 900
                If D1!Valor03 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion03 & "', 22, 'LEY 900', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor03 & ", " & D1!Costo03 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 925
                If D1!Valor04 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion04 & "', 23, 'LEY 925', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor04 & ", " & D1!Costo04 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 999
                If D1!Valor05 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion05 & "', 24, 'LEY 999', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor05 & ", " & D1!Costo05 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Joyería 925
                If D1!Valor06 <> 0 Then
                   Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, Folio, Cliente, Motivo, Descripcion02, NoPago, Autorizo, Prestamo, Valor01, Valor02, CapitalPrestado, CapitalRecuperado, Valor03, Estatus, NombreUsuario) " & _
                         "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', " & D1!folio & ", '" & VCliente & "', '" & VTipoCliente & "', '" & D1!Descripcion06 & "', 25, 'JOYERIA 925', " & D1!Prestamo & ", " & IIf(SwPrestamo = False, D1!Prestamo, 0) & ", " & IIf(SwPrestamo = False, D1!Interes, 0) & ", " & D1!Valor06 & ", " & D1!Costo06 & ", " & D1!PInteres & ", '" & D1!TipoPrestamo & "', '" & VUsuario & "')"
                   SBUFFER.Execute (Sql)
                   If SwPrestamo = False Then SwPrestamo = True
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraOroConsolidado(Per As String, Cat As String, TP As String, Tabla As String)
    '****************************************************************************************
    '*                                                                                      *
    '*     C O M P R A    D E    O R O    Y    P L A T A    C O N S O L I D A D O    Y      *
    '*     P R E S T A M O S    D E    O R O    Y    P L A T A    C O N S O L I D A D O     *
    '*                                                                                      *
    '****************************************************************************************
    Dim SwPrestamo As Boolean
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Venta de Oro Pesos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "(FechaBoleta >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "FechaBoleta <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                                           "Estatus <> 'CA' AND " & _
                                           "Estatus <> 'CN' AND " & _
                                           "Estatus <> 'CI' AND " & _
                                           "Periodo " & Per & " AND " & _
                                           "NoCategoria " & Cat & " AND " & _
                                           "TipoPrestamo " & TP & " " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       For I = 1 To 13
           VValores(I) = 0
           PValores(I) = 0
           RValores(I) = 0
           DiezValores(I) = 0
       Next I
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             If Tabla = "C" Then
                UpdateStatus NARANJA, "COMPRA DE ORO Y PLATA CONSOLIDADO    ", Avance, Contador / Registros, True
             Else
                UpdateStatus NARANJA, "PRESTAMOS DE ORO Y PLATA CONSOLIDADO    ", Avance, Contador / Registros, True
             End If
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VFecha = Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             SwPrestamo = False
             If D1!NoCategoria = 1 Or D1!NoCategoria = 2 Or D1!NoCategoria = 3 Then
                '*****************
                '*               *
                '*     O R O     *
                '*               *
                '*****************
                '----- Verifico 8 Kilates
                If D1!Valor01 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo01 * D1!Valor01, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(1) = VValores(1) + D1!Valor01
                   PValores(1) = PValores(1) + VCapitalSeparado
                   RValores(1) = RValores(1) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(1) = DiezValores(1) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 1"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor01 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 1"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 1, '8K', " & D1!Valor01 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 Kilates
                If D1!Valor02 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo02 * D1!Valor02, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(2) = VValores(2) + D1!Valor02
                   PValores(2) = PValores(2) + VCapitalSeparado
                   RValores(2) = RValores(2) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 2"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor02 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 2"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, Valor02) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 2, '10K', " & D1!Valor02 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", 0)"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 14 Kilates
                If D1!Valor03 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo03 * D1!Valor03, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(3) = VValores(3) + D1!Valor03
                   PValores(3) = PValores(3) + VCapitalSeparado
                   RValores(3) = RValores(3) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(3) = DiezValores(3) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 3"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor03 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 3"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 3, '14K', " & D1!Valor03 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 18 Kilates
                If D1!Valor04 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo04 * D1!Valor04, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(4) = VValores(4) + D1!Valor04
                   PValores(4) = PValores(4) + VCapitalSeparado
                   RValores(4) = RValores(4) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(4) = DiezValores(4) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 4"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor04 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 4"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 4, '18K', " & D1!Valor04 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 21 Kilates
                If D1!Valor05 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo05 * D1!Valor05, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(5) = VValores(5) + D1!Valor05
                   PValores(5) = PValores(5) + VCapitalSeparado
                   RValores(5) = RValores(5) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(5) = DiezValores(5) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 5"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor05 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 5"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 5, '21K', " & D1!Valor05 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico ORO FINO
                If D1!Valor06 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo06 * D1!Valor06, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(6) = VValores(6) + D1!Valor06
                   PValores(6) = PValores(6) + VCapitalSeparado
                   RValores(6) = RValores(6) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(6) = DiezValores(6) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 6"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor06 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 6"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 6, 'ORO FINO', " & D1!Valor06 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico MEDALLA
                If D1!Valor07 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo07 * D1!Valor07, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(7) = VValores(7) + D1!Valor07
                   PValores(7) = PValores(7) + VCapitalSeparado
                   RValores(7) = RValores(7) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(7) = DiezValores(7) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 7"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor07 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 7"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 7, 'MEDALLA', " & D1!Valor07 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2 PESOS ORO
                If D1!Valor08 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format((D1!Costo08 / 1.7) * (D1!Valor08 * 1.7), "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(8) = VValores(8) + (D1!Valor08 * 1.7)
                   PValores(8) = PValores(8) + VCapitalSeparado
                   RValores(8) = RValores(8) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(8) = DiezValores(8) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 8"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor08 * 1.7 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 8"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 8, '2 PESOS ORO', " & D1!Valor08 * 1.7 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 2.5 PESOS ORO
                If D1!Valor09 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format((D1!Costo09 / 2.1) * (D1!Valor09 * 2.1), "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(9) = VValores(9) + (D1!Valor09 * 2.1)
                   PValores(9) = PValores(9) + VCapitalSeparado
                   RValores(9) = RValores(9) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(9) = DiezValores(9) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 9"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor09 * 2.1 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 9"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 9, '2.5 PESOS ORO', " & D1!Valor09 * 2.1 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 5 PESOS ORO
                If D1!Valor10 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format((D1!Costo10 / 4.1) * (D1!Valor10 * 4.1), "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(10) = VValores(10) + (D1!Valor10 * 4.1)
                   PValores(10) = PValores(10) + VCapitalSeparado
                   RValores(10) = RValores(10) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(10) = DiezValores(10) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 10"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor10 * 4.1 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 10"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 10, '5 PESOS ORO', " & D1!Valor10 * 4.1 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 10 PESOS ORO
                If D1!Valor11 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format((D1!Costo11 / 8.3) * (D1!Valor11 * 8.3), "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(11) = VValores(11) + (D1!Valor11 * 8.3)
                   PValores(11) = PValores(11) + VCapitalSeparado
                   RValores(11) = RValores(11) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(11) = DiezValores(11) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 11"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor11 * 8.3 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 11"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 11, '10 PESOS ORO', " & D1!Valor11 * 8.3 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 20 PESOS ORO
                If D1!Valor12 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format((D1!Costo12 / 16.6) * (D1!Valor12 * 16.6), "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(12) = VValores(12) + (D1!Valor12 * 16.6)
                   PValores(12) = PValores(12) + VCapitalSeparado
                   RValores(12) = RValores(12) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(12) = DiezValores(12) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 12"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor12 * 16.6 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 12"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 12, '20 PESOS ORO', " & D1!Valor12 * 16.6 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico 50 PESOS ORO
                If D1!Valor13 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format((D1!Costo13 / 41.6) * (D1!Valor13 * 41.6), "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(13) = VValores(13) + (D1!Valor13 * 41.6)
                   PValores(13) = PValores(13) + VCapitalSeparado
                   RValores(13) = RValores(13) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(13) = DiezValores(13) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 13"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor13 * 41.6 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 13"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 13, '50 PESOS ORO', " & D1!Valor13 * 41.6 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
             Else
                '*********************
                '*                   *
                '*     P L A T A     *
                '*                   *
                '*********************
                '----- Verifico Ley 500
                If D1!Valor01 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo01 * D1!Valor01, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(20) = VValores(20) + D1!Valor01
                   PValores(20) = PValores(20) + VCapitalSeparado
                   RValores(20) = RValores(20) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(20) = DiezValores(20) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 20"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor01 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 20"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 20, 'LEY 500', " & D1!Valor01 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 720
                If D1!Valor02 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo02 * D1!Valor02, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(21) = VValores(21) + D1!Valor02
                   PValores(21) = PValores(21) + VCapitalSeparado
                   RValores(21) = RValores(21) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 21"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor02 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 21"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, Valor02) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 21, 'LEY 720', " & D1!Valor02 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", 0)"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 900
                If D1!Valor03 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo03 * D1!Valor03, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(22) = VValores(22) + D1!Valor03
                   PValores(22) = PValores(22) + VCapitalSeparado
                   RValores(22) = RValores(22) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(22) = DiezValores(22) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 22"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor03 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 22"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 22, 'LEY 900', " & D1!Valor03 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 925
                If D1!Valor04 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo04 * D1!Valor04, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(23) = VValores(23) + D1!Valor04
                   PValores(23) = PValores(23) + VCapitalSeparado
                   RValores(23) = RValores(23) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(23) = DiezValores(23) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 23"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor04 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 23"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 23, 'LEY 925', " & D1!Valor04 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Ley 999
                If D1!Valor05 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo05 * D1!Valor05, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(24) = VValores(24) + D1!Valor05
                   PValores(24) = PValores(24) + VCapitalSeparado
                   RValores(24) = RValores(24) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(24) = DiezValores(24) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 24"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor05 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 24"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 24, 'LEY 999', " & D1!Valor05 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
                '----- Verifico Joyería 925
                If D1!Valor06 <> 0 Then
                   '----- Calculo Capital de esta Categoría
                   VCapitalSeparado = Val(Format(D1!Costo06 * D1!Valor06, "0000000000000.00"))
                   '----- Acumulo Totales
                   VValores(25) = VValores(25) + D1!Valor06
                   PValores(25) = PValores(25) + VCapitalSeparado
                   RValores(25) = RValores(25) + IIf(SwPrestamo = False, VCapitalSeparado, 0)
                   DiezValores(25) = DiezValores(25) + D1!Valor02
                   '----- Verifico el Kilataje
                   Set D2 = New ADODB.Recordset
                   Sql = "SELECT * FROM ReporteMovimientosBUFFER WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                      "NoPago = 25"
                   D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D2, "") = False Then
                      Sql = "UPDATE ReporteMovimientosBUFFER SET CapitalPrestado = CapitalPrestado + " & D1!Valor06 & ", " & _
                                                                "Prestamo = Prestamo + " & VCapitalSeparado & ", " & _
                                                                "IVA = IVA + " & D1!Valor02 & ", " & _
                                                                "InteresPorCobrar = InteresPorCobrar + " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & " " & _
                                                          "WHERE FechaOrden = '" & D1!FechaBoleta & "' AND " & _
                                                                "NoPago = 25"
                      SBUFFER.Execute (Sql)
                   Else
                      Sql = "INSERT INTO ReporteMovimientosBUFFER(Fecha, FechaOrden, NoPago, Autorizo, CapitalPrestado, Prestamo, InteresPorCobrar, IVA) " & _
                            "VALUES('" & VFecha & "', '" & D1!FechaBoleta & "', 25, 'JOYERIA 925', " & D1!Valor06 & ", " & VCapitalSeparado & ", " & IIf(SwPrestamo = False, VCapitalSeparado, 0) & ", " & D1!Valor02 & ")"
                      SBUFFER.Execute (Sql)
                   End If
                   If SwPrestamo = False Then SwPrestamo = True
                End If
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentasAparatos()
    '*************************************************
    '*                                               *
    '*     C O M P R A    D E    A P A R A T O S     *
    '*                                               *
    '*************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Venta de Aparatos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusBoleta, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes , SICAEMovimientosCaja.FechaMovimiento " & _
          "FROM SICAEMovimientosCaja " & _
          "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
          "GROUP BY SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.TipoMovimiento, SICAEMovimientosCaja.NoUsuario, SICAEBoletas.NoCategoria, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCliente, SICAEBoletas.Estatus, SICAEMovimientosCaja.Importe, SICAEMovimientosCaja.Estatus, SICAEBoletas.Interes, SICAEMovimientosCaja.FechaMovimiento, SICAEBoletas.Periodo " & _
          "HAVING SICAEMovimientosCaja.TipoMovimiento = 1 AND " & _
                 "SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                 "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                 "SICAEBoletas.Estatus <> 'CA' AND " & _
                 "SICAEBoletas.Estatus <> 'CN' AND " & _
                 "SICAEBoletas.Estatus <> 'CI' AND " & _
                 "SICAEBoletas.Periodo = 1 AND " & _
                 "SICAEBoletas.NoCategoria = 5 AND " & _
                 "SICAEBoletas.TipoPrestamo = 'TR' " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE APARATOS  ", Avance, Contador / Registros, True
             '----- Obtengo Descripciones
             VUsuario = DameUsuario(D1!NoUsuario)
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             VCliente = DameNombreCliente(D1!NoCliente)
             '----- Valido Descripciones Vacias
             If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
             If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
             If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D1!folio))
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Descripcion01, Folio, Cliente, CapitalPrestado, CapitalRecuperado, InteresPorCobrar, InteresCobrado, Estatus, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', '" & VDescripcion & "', " & D1!folio & ", '" & VCliente & "', " & D1!Importe & ", " & VCapitalRecuperado & ", " & D1!Interes & ", " & VInteresCobrado & ", '" & D1!EstatusBoleta & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ", " & PValores(9) & ", " & PValores(10) & ", " & PValores(11) & ", " & PValores(12) & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentasAparatosVigente()
    '******************************************************************
    '*                                                                *
    '*     C O M P R A    D E    A P A R A T O S    V I G E N T E     *
    '*                                                                *
    '******************************************************************
    '----- Selecciono Datos
    Set D0 = New ADODB.Recordset
    '----- Venta de Aparatos
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Estatus = 'PE' AND " & _
                                           "TipoPrestamo = 'TR' AND " & _
                                           "Periodo = 1 AND " & _
                                           "NoCategoria = 5 " & _
                                           "ORDER BY Folio"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D0.MoveLast
       Registros = D0.RecordCount
       D0.MoveFirst
       Contador = 0
       While Not D0.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRA DE APARATOS VIGENTE  ", Avance, Contador / Registros, True
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(NoSucursalGLOBAL, D0!folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
             '----- Obtengo Fecha de Boleta
             VFecha = Format(Mid(D0!FechaBoleta, 7, 2) + "/" + Mid(D0!FechaBoleta, 5, 2) + "/" + Mid(D0!FechaBoleta, 1, 4), "dd-mmm-yyyy")
             '----- Inserto Folios Posibles para Adjudicar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, DiasVencidos, FechaVencimiento, DFechaVencimiento, TipoPrestamo) " & _
                   "VALUES(" & D0!folio & ", '" & VCliente & "', '" & VDescripcion & "', " & D0!Prestamo & ", " & D0!Interes & ", 1, '" & D0!FechaBoleta & "', '" & VFecha & "', '" & D0!Estatus & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraPagosAcumulados(TP As String, AV As String)
    '*******************************************************************
    '*                                                                 *
    '*     R E C A R G O S    Y    R E P O R T E   E X T R A V I O     *
    '*                                                                 *
    '*******************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEPagosAcumulados.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Inicializo Valores
    For I = 1 To 10
        VRecargos(I, 1) = 0
        VRecargos(I, 2) = 0
    Next I
    '----- Pagos Acumualdos (Recargos, Reporte Extravio, Comisión Proporcional)
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioMovimiento, SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.ImporteReal, " & _
             "SICAEPagosAcumulados.Estatus, SICAEPagosAcumulados.TipoRecargo, SICAEPagosAcumulados.NoUsuario, SICAECatalogoClientes.NombreCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCategoria " & _
             "FROM (SICAEPagosAcumulados " & _
             "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosAcumulados.TipoPago IN (" & TP & ") AND " & _
                   "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                  "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    Else
       Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioMovimiento, SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.ImporteReal, " & _
             "SICAEPagosAcumulados.Estatus, SICAEPagosAcumulados.TipoRecargo, SICAEPagosAcumulados.NoUsuario, SICAECatalogoClientes.NombreCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCategoria " & _
             "FROM SICAEPagosAcumulados " & _
             "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosAcumulados.TipoPago IN (" & TP & ") AND " & _
                   "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                  "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, AV + "  ", Avance, Contador / Registros, True
             '----- Obtengo Tipo de Recargo
             Select Case D1!TipoRecargo
                    Case Is = 0
                         VTipoRecargo = "NORMAL"
                    Case Is = 1
                         VTipoRecargo = "INTERES CORRIDO"
                    Case Is = 2
                         VTipoRecargo = "DEFINIDO POR USUARIO"
                    Case Is = 3
                         VTipoRecargo = "MINIMOS"
             End Select
             '----- Separo Valores de Pagos y de Tradicional
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                PValores(1) = D1!ImportePagado: PValores(2) = D1!ImporteReal: PValores(3) = D1!ImporteReal - D1!ImportePagado: PValores(7) = 1
                PValores(4) = 0: PValores(5) = 0: PValores(6) = 0: PValores(8) = 0
             Else
                '----- Tradicional
                PValores(1) = 0: PValores(2) = 0: PValores(3) = 0: PValores(7) = 0
                PValores(4) = D1!ImportePagado: PValores(5) = D1!ImporteReal: PValores(6) = D1!ImporteReal - D1!ImportePagado: PValores(8) = 1
             End If
             '----- Acumulo para Recargos
             If AV = "RECARGOS" Then
                If D1!TipoPrestamo = "PF" Then
                   VRecargos(D1!NoCategoria, 1) = VRecargos(D1!NoCategoria, 1) + D1!ImportePagado
                Else
                   VRecargos(D1!NoCategoria, 2) = VRecargos(D1!NoCategoria, 2) + D1!ImportePagado
                End If
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, Cliente, CapitalPrestado, InteresPorCobrar, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameNombreUsuario(D1!NoUsuario) & "', " & D1!FolioMovimiento & ", '" & VTipoRecargo & "', " & D1!FolioBoleta & ", '" & D1!NombreCliente & "', " & D1!ImportePagado & ", " & D1!ImporteReal & ", '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraAdjudicaciones()
    '***************************************
    '*                                     *
    '*     A D J U D I C A C I O N E S     *
    '*                                     *
    '***************************************
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas " & _
          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "Estatus = 'EN' AND " & _
               "(FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       VPrestamoPF = 0: VComisionPF = 0: VBonificacionPF = 0
       VPrestamoTR = 0: VComisionTR = 0: VBonificacionTR = 0
       VPrestamoCOM = 0: VComisionCOM = 0: VBonificacionCOM = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "ADJUDICACIONES  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             For I = 1 To 30: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(D1!NoSucursal, D1!folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D1!NoCliente), 70)
             '----- Obtengo Tipo de Prestamo
             VTipoPrestamo = IIf(D1!TipoPrestamo = "PF", "PAGOS", "TRADICIONAL")
             '----- Obtengo Nombre de Categoría
             VCategoria = DameNombreCategoria(D1!NoCategoria)
             '----- Guardo Kilatejes
             Select Case D1!NoCategoria
                    Case Is = 1
                         VValores(1) = D1!Valor01
                         VValores(2) = D1!Valor02
                         VValores(3) = D1!Valor03
                         VValores(4) = D1!Valor04
                         VValores(5) = D1!Valor05
                         VValores(6) = D1!Valor06
                         VValores(7) = D1!Valor07
                         VValores(16) = D1!Valor08 * 1.7
                         VValores(17) = D1!Valor09 * 2.1
                         VValores(18) = D1!Valor10 * 4.1
                         VValores(19) = D1!Valor11 * 8.3
                         VValores(20) = D1!Valor12 * 16.6
                         VValores(21) = D1!Valor13 * 41.6
                    Case Is = 2
                         VValores(2) = D1!Valor01
                         VValores(3) = D1!Valor02
                         VValores(4) = D1!Valor03
                         VValores(8) = D1!Valor04
                         VValores(9) = D1!Valor05
                         VValores(10) = D1!Valor06
                    Case Is = 3
                         VValores(11) = D1!Valor01
                         VValores(12) = D1!Valor02
                         VValores(13) = D1!Valor03
                         VValores(14) = D1!Valor04
                         VValores(15) = D1!Valor05
                    Case Is = 7
                         VValores(22) = D1!Valor01
                         VValores(23) = D1!Valor02
                         VValores(24) = D1!Valor03
                         VValores(25) = D1!Valor04
                         VValores(26) = D1!Valor05
                         VValores(27) = D1!Valor06
             End Select
             '----- Obtengo Bonificaciones de Comisiones por LIQUIDACION TOTAL
             VBonificaciones = 0
             If D1!TipoPrestamo = "PF" Then
                VBonificaciones = DameBonificacionesComisionesLiquidacionTotal(NoSucursalGLOBAL, D1!folio)
             End If
             '----- Sumarizo por Tipo de Sistema de PRESTAMO
             If D1!TipoPrestamo = "PF" Then
                '----- P A G O S
                VPrestamoPF = VPrestamoPF + D1!Prestamo
                VComisionPF = VComisionPF + D1!Interes
                VBonificacionPF = VBonificacionPF + VBonificaciones
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo <> 1 Then
                '----- T R A D I C I O N A L
                VPrestamoTR = VPrestamoTR + D1!Prestamo
                VComisionTR = VComisionTR + D1!Interes
                VBonificacionTR = VBonificacionTR + VBonificaciones
             End If
             If D1!TipoPrestamo = "TR" And D1!Periodo = 1 Then
                '----- C O M P R A S
                VPrestamoCOM = VPrestamoCOM + D1!Prestamo
                VComisionCOM = VComisionCOM + D1!Interes
                VBonificacionCOM = VBonificacionCOM + VBonificaciones
             End If
             '----- Inserto Folios Posibles para Liquidar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, Valor22, Valor23, Valor24, Valor25, Valor26, Valor27, Categoria, TipoPrestamo, InteresCobrado) " & _
                   "VALUES(" & D1!folio & ", '" & Trim(VCliente) & "', '" & VDescripcion & "', " & D1!Prestamo & ", " & D1!Interes & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & _
                   VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", " & VValores(22) & ", " & VValores(23) & ", " & VValores(24) & ", " & VValores(25) & ", " & _
                   VValores(26) & ", " & VValores(27) & ", '" & VCategoria & "', '" & D1!TipoPrestamo & "', " & VBonificaciones & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Inserto Valores Acumulados
    SBUFFER.Execute ("DELETE FROM ReporteAcumuladosBUFFER")
    Sql = "INSERT INTO ReporteAcumuladosBUFFER(FValor01, FValor02, FValor03, FValor04, FValor05, FValor06, FValor07, FValor08, FValor09) " & _
          "VALUES(" & VPrestamoPF & ", " & VComisionPF & ", " & VBonificacionPF & ", " & VPrestamoTR & ", " & VComisionTR & ", " & VBonificacionTR & ", " & _
          VPrestamoCOM & ", " & VComisionCOM & ", " & VBonificacionCOM & ")"
    SBUFFER.Execute (Sql)
End Sub
Private Sub GeneraCancelacionesBoletas()
    '*************************************************************
    '*                                                           *
    '*     C A N C E L A C I O N E S    D E    B O L E T A S     *
    '*                                                           *
    '*************************************************************
    '----- Cancelaciones de Boletas
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') AND " & _
                                          "(Estatus = 'CA' OR Estatus = 'CI' OR Estatus = 'CN') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE BOLETAS  ", Avance, Contador / Registros, True
             '----- Separo Valores de Pagos y de Tradicional
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                PValores(1) = 1
                PValores(2) = 0
             Else
                '----- Tradicional
                PValores(1) = 0
                PValores(2) = 1
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Folio, Autorizo, Motivo, Fecha, Estatus, FechaOrden, IVA, Prestamo, Cliente, Valor01, Valor02) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', " & D1!folio & ", '" & DameUsuario(D1!NoAutorizoCancelar) & "', '" & D1!MotivoCancelar & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!Estatus & "', '" & D1!FechaCancelacion & "', " & IvaGLOBAL & ", " & D1!Prestamo + D1!Interes & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(2) & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraNotasCredito()
    '*********************************************
    '*                                           *
    '*     N O T A S    D E    C R E D I T O     *
    '*                                           *
    '*********************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAENotasCredito.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Notas de Crédito
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAENotasCredito.*, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, SICAEBoletas.Interes " & _
          "FROM SICAENotasCredito " & _
          "INNER JOIN SICAEBoletas ON SICAENotasCredito.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAENotasCredito.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAENotasCredito.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAENotasCredito.Estatus = 'A' AND " & _
               "(SICAENotasCredito.FechaNota >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAENotasCredito.FechaNota <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "NOTAS DE CREDITO  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha
             VFecha = Format(Mid(D1!FechaNota, 7, 2) + "/" + Mid(D1!FechaNota, 5, 2) + "/" + Mid(D1!FechaNota, 1, 4), "dd-mmm-yyyy")
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, FolioBoleta, Cliente, CapitalPrestado, Motivo, NombreCategoriaPrestamo) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & VFecha & "', '" & D1!FechaNota & "', " & D1!FolioNota & ", " & D1!FolioBoleta & ", '" & DameNombreCliente(D1!NoCliente) & "', " & D1!Cantidad & ", '" & D1!TipoPrestamo & "', '" & D1!Autorizo & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraRecuperacionAdjudicacion()
    '************************************************************************
    '*                                                                      *
    '*     R E C U P E R A C I O N    D E    A D J U D I C A C I O N E S    *
    '*                                                                      *
    '************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEBoletasRecuperadas.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Boletas Recuperadas de Adjudicación
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasRecuperadas.*, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria " & _
          "FROM SICAEBoletasRecuperadas " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasRecuperadas.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasRecuperadas.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasRecuperadas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasRecuperadas.Estatus = 'A' AND " & _
               "(SICAEBoletasRecuperadas.FechaRecuperacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasRecuperadas.FechaRecuperacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "RECUPERACION DE ADJUDICACIONES  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha de Recuperación
             VFecha = Format(Mid(D1!FechaRecuperacion, 7, 2) + "/" + Mid(D1!FechaRecuperacion, 5, 2) + "/" + Mid(D1!FechaRecuperacion, 1, 4), "dd-mmm-yyyy")
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, FolioBoleta, Cliente, Valor01, Valor02, Valor03, Valor05, Valor06, Motivo) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & VFecha & "', '" & D1!FechaRecuperacion & "', " & D1!FolioRecuperacion & ", " & D1!FolioBoleta & ", '" & _
                   DameNombreCliente(D1!NoCliente) & "', " & D1!Capital & ", " & D1!SubTotalComision & ", " & D1!Recargos & ", " & D1!Penalizacion & ", " & D1!IvaComision & ", '" & _
                   DameTipoPrestamoBoleta(NoSucursalGLOBAL, D1!FolioBoleta) & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentaJoyeria()
    '*********************************************
    '*                                           *
    '*     V E N T A    D E    J O Y E R I A     *
    '*                                           *
    '*********************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEVentasJoyeriaGeneral.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql2 = " AND SICAEVentasJoyeriaPagos.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Ventas de Joyería (TOTAL y SEPARADO)
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "Estatus in ('A','E') AND " & _
                                                       "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                        "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "VENTA DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             VPago = 0: VVentas = 0: VSeparado = 0: VLiquidacion = 0
             '----- Obtengo Pago de Separado
             If D1!TipoVenta = "S" Then
                Set D2 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                "FolioRemision = " & D1!FolioRemision & " AND " & _
                                                                "NoPago = 1 AND " & _
                                                                "Estatus IN ('A','E')"
                D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D2, "") = False Then
                   If D1!Modo <> "M" Then
                      VPago = IIf(IsNull(D2!Importe), 0, D2!Importe)
                      VSeparado = IIf(IsNull(D2!Importe), 0, D2!Importe)
                   Else
                      VPago = IIf(IsNull(D2!ImporteEfectivo), 0, D2!ImporteEfectivo) + _
                              IIf(IsNull(D2!ImporteVoucher), 0, D2!ImporteVoucher) + _
                              IIf(IsNull(D2!ImporteDebito), 0, D2!ImporteDebito)
                      VSeparado = IIf(IsNull(D2!ImporteEfectivo), 0, D2!ImporteEfectivo) + _
                                  IIf(IsNull(D2!ImporteVoucher), 0, D2!ImporteVoucher) + _
                                  IIf(IsNull(D2!ImporteDebito), 0, D2!ImporteDebito)
                   End If
                End If
             End If
             '----- Obtengo Pago de Venta Total
             If D1!TipoVenta = "T" Then
                If D1!Modo <> "M" Then
                   VPago = IIf(IsNull(D1!TotalPagar), 0, D1!TotalPagar)
                   VVentas = IIf(IsNull(D1!TotalPagar), 0, D1!TotalPagar)
                Else
                   VPago = IIf(IsNull(D1!ImporteEfectivo), 0, D1!ImporteEfectivo) + _
                           IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + _
                           IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                   VVentas = IIf(IsNull(D1!ImporteEfectivo), 0, D1!ImporteEfectivo) + _
                             IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + _
                             IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                End If
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NoPago, NombreCategoriaPrestamo, Cliente, Estatus, Autorizo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & D1!FolioRemision & ", 1, '" & D1!FolioNota & "', '" & D1!Cliente & "', '" & D1!TipoVenta & "', '" & D1!Modo & "', " & D1!TotalPagar & ", " & VPago & ", " & VVentas & ", " & VSeparado & ", " & VLiquidacion & ", 0)"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Ventas de Joyería (PAGOS)
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaPagos.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteEfectivo, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaPagos.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('P','L') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasJoyeriaPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS VENTA DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             VVentas = 0: VSeparado = 0: VLiquidacion = 0: VPagoLiquidacion = 0
             '----- Separo Pagos y Liquidaciones
             If D1!TipoVenta = "P" Then
                If D1!Modo <> "M" Then
                   VSeparado = IIf(IsNull(D1!Importe), 0, D1!Importe)
                Else
                   VSeparado = IIf(IsNull(D1!ImporteEfectivo), 0, D1!ImporteEfectivo) + _
                               IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + _
                               IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                End If
             Else
                If D1!Modo <> "M" Then
                   VLiquidacion = IIf(IsNull(D1!Importe), 0, D1!Importe)
                Else
                   VLiquidacion = IIf(IsNull(D1!ImporteEfectivo), 0, D1!ImporteEfectivo) + _
                                  IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + _
                                  IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                End If
                VPagoLiquidacion = DamePagosRealizadosJoyeriaLiquidacion(NoSucursalGLOBAL, D1!FolioRemision, D1!Modo, "E")
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NoPago, NombreCategoriaPrestamo, Cliente, Estatus, Autorizo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaPago, 7, 2) + "/" + Mid(D1!FechaPago, 5, 2) + "/" + Mid(D1!FechaPago, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaPago & "', " & D1!FolioRemision & ", " & D1!NoPago & ", '" & D1!FolioNota & "', '" & D1!Cliente & "', '" & D1!TipoVenta & "', '" & D1!Modo & "', " & D1!TotalPagar & ", " & D1!Importe & ", " & VVentas & ", " & VSeparado & ", " & VLiquidacion & ", " & VPagoLiquidacion & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesVentaJoyeria()
    '**************************************************************************
    '*                                                                        *
    '*     C A N C E L A C I O N E S    V E N T A    D E    J O Y E R I A     *
    '*                                                                        *
    '**************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEVentasJoyeriaGeneral.NoUsuarioCancelacion = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql2 = " AND SICAEVentasJoyeriaPagos.NoUsuarioCancelacion = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Ventas de Joyería (TOTAL y SEPARADO)
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "Estatus = 'C' AND " & _
                                                       "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                        "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES VENTA DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             VPago = 0
             '----- Obtengo Pago de Separado
             If D1!TipoVenta = "S" Then
                Set D2 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioRemision = " & D1!FolioRemision & " AND " & _
                                                                  "NoPago = 1 AND " & _
                                                                  "Estatus = 'C'"
                D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D2, "") = False Then
                   VPago = IIf(IsNull(D2!Importe), 0, D2!Importe)
                End If
             End If
             '----- Obtengo Pago de Venta Total
             If D1!TipoVenta = "T" Then
                VPago = IIf(IsNull(D1!TotalPagar), 0, D1!TotalPagar)
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NoPago, NombreCategoriaPrestamo, Cliente, Estatus, Autorizo, Valor01, Valor02) " & _
                   "VALUES(" & D1!NoUsuarioCancelacion & ", '" & DameUsuario(D1!NoUsuarioCancelacion) & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', " & D1!FolioRemision & ", 1, '" & D1!FolioNota & "', '" & D1!Cliente & "', '" & D1!TipoVenta & "', '" & D1!Modo & "', " & D1!TotalPagar & ", " & VPago & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Cancelaciones de Ventas de Joyería (PAGOS)
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaGeneral.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar, SICAEVentasJoyeriaPagos.NoUsuarioCancelacion, SICAEVentasJoyeriaPagos.FechaCancelacion, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus = 'C' AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta = 'P' AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasJoyeriaPagos.FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE PAGOS VENTA DE JOYERIA  ", Avance, Contador / Registros, True
             '----- Determino Pago
             VPago = IIf(IsNull(D1!Importe), 0, D1!Importe)
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NoPago, NombreCategoriaPrestamo, Cliente, Estatus, Autorizo, Valor01, Valor02) " & _
                   "VALUES(" & D1!NoUsuarioCancelacion & ", '" & DameUsuario(D1!NoUsuarioCancelacion) & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', " & D1!FolioRemision & ", " & D1!NoPago & ", '" & D1!FolioNota & "', '" & D1!Cliente & "', '" & D1!TipoVenta & "', '" & D1!Modo & "', " & D1!TotalPagar & ", " & VPago & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraVentaJoyeriaCredito()
    '*******************************************************************
    '*                                                                 *
    '*     V E N T A    D E    J O Y E R I A     A    C R E D I T O    *
    '*                                                                 *
    '*******************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEVentasJoyeriaGeneral.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql2 = " AND SICAEVentasJoyeriaPagos.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Ventas de Joyería (TOTAL y SEPARADO)
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEVentasJoyeriaGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "Estatus IN ('A','E') AND " & _
                                                        "Modo IN ('V','B','D','M') AND " & _
                                                       "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                        "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "VENTA DE JOYERIA A CREDITO  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             VPago = 0: VVentas = 0: VSeparado = 0: VLiquidacion = 0
             '----- Obtengo Pago de Separado
             If D1!TipoVenta = "S" Then
                Set D2 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEVentasJoyeriaPagos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioRemision = " & D1!FolioRemision & " AND " & _
                                                                  "NoPago = 1 AND " & _
                                                                  "Estatus IN ('A','E')"
                D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D2, "") = False Then
                   If D2!Modo <> "M" Then
                      VPago = IIf(IsNull(D2!Importe), 0, D2!Importe)
                      VSeparado = IIf(IsNull(D2!Importe), 0, D2!Importe)
                   Else
                      VPago = IIf(IsNull(D2!ImporteVoucher), 0, D2!ImporteVoucher) + IIf(IsNull(D2!ImporteDebito), 0, D2!ImporteDebito)
                      VSeparado = IIf(IsNull(D2!ImporteVoucher), 0, D2!ImporteVoucher) + IIf(IsNull(D2!ImporteDebito), 0, D2!ImporteDebito)
                   End If
                   VModo = IIf(IsNull(D2!Modo), "", D2!Modo)
                End If
             End If
             '----- Obtengo Pago de Venta Total
             If D1!TipoVenta = "T" Then
                If D1!Modo <> "M" Then
                   VPago = IIf(IsNull(D1!TotalPagar), 0, D1!TotalPagar)
                   VVentas = IIf(IsNull(D1!TotalPagar), 0, D1!TotalPagar)
                Else
                   VPago = IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                   VVentas = IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                   'VVentas = IIf(IsNull(D1!TotalPagar), 0, D1!TotalPagar)
                End If
                VModo = IIf(IsNull(D1!Modo), "", D1!Modo)
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NoPago, NombreCategoriaPrestamo, Cliente, Estatus, Autorizo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & D1!FolioRemision & ", 1, '" & D1!FolioNota & "', '" & D1!Cliente & "', '" & D1!TipoVenta & "', '" & VModo & "', " & D1!TotalPagar & ", " & VPago & ", " & VVentas & ", " & VSeparado & ", " & VLiquidacion & ", 0)"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Ventas de Joyería (PAGOS)
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEVentasJoyeriaGeneral.NoSucursal, SICAEVentasJoyeriaGeneral.FolioRemision, SICAEVentasJoyeriaPagos.Modo, SICAEVentasJoyeriaPagos.NoPago, SICAEVentasJoyeriaPagos.FechaPago, SICAEVentasJoyeriaPagos.Importe, SICAEVentasJoyeriaPagos.ImporteVoucher, SICAEVentasJoyeriaPagos.ImporteDebito, SICAEVentasJoyeriaPagos.Estatus, SICAEVentasJoyeriaPagos.TipoVenta, SICAEVentasJoyeriaPagos.Modo AS ModoPago, SICAEVentasJoyeriaGeneral.Cliente, SICAEVentasJoyeriaGeneral.TotalPagar , SICAEVentasJoyeriaPagos.NoUsuario, SICAEVentasJoyeriaGeneral.FolioNota " & _
          "FROM SICAEVentasJoyeriaGeneral " & _
          "INNER JOIN SICAEVentasJoyeriaPagos ON SICAEVentasJoyeriaGeneral.NoSucursal = SICAEVentasJoyeriaPagos.NoSucursal AND " & _
                                                "SICAEVentasJoyeriaGeneral.FolioRemision = SICAEVentasJoyeriaPagos.FolioRemision " & _
          "WHERE SICAEVentasJoyeriaPagos.Estatus IN ('A','E') AND " & _
                "SICAEVentasJoyeriaPagos.TipoVenta IN ('P','L') AND " & _
                "SICAEVentasJoyeriaPagos.Modo IN ('V','B','D','M') AND " & _
                "SICAEVentasJoyeriaGeneral.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
               "(SICAEVentasJoyeriaPagos.FechaPago >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEVentasJoyeriaPagos.FechaPago <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "PAGOS VENTA DE JOYERIA A CREDITO  ", Avance, Contador / Registros, True
             '----- Inicializo Valores
             VVentas = 0: VSeparado = 0: VLiquidacion = 0: VPagoLiquidacion = 0
             '----- Separo Pagos y Liquidaciones
             If D1!TipoVenta = "P" Then
                If D1!ModoPago <> "M" Then
                   VSeparado = IIf(IsNull(D1!Importe), 0, D1!Importe)
                   VPago = IIf(IsNull(D1!Importe), 0, D1!Importe)
                Else
                   VSeparado = IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                   VPago = IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                End If
             Else
                If D1!ModoPago <> "M" Then
                   VLiquidacion = IIf(IsNull(D1!Importe), 0, D1!Importe)
                   VPago = IIf(IsNull(D1!Importe), 0, D1!Importe)
                Else
                   VLiquidacion = IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                   VPago = IIf(IsNull(D1!ImporteVoucher), 0, D1!ImporteVoucher) + IIf(IsNull(D1!ImporteDebito), 0, D1!ImporteDebito)
                End If
                VPagoLiquidacion = DamePagosRealizadosJoyeriaLiquidacion(NoSucursalGLOBAL, D1!FolioRemision, D1!ModoPago, "C")
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NoPago, NombreCategoriaPrestamo, Cliente, Estatus, Autorizo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaPago, 7, 2) + "/" + Mid(D1!FechaPago, 5, 2) + "/" + Mid(D1!FechaPago, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaPago & "', " & D1!FolioRemision & ", " & D1!NoPago & ", '" & D1!FolioNota & "', '" & D1!Cliente & "', '" & D1!TipoVenta & "', '" & D1!Modo & "', " & D1!TotalPagar & ", " & VPago & ", " & VVentas & ", " & VSeparado & ", " & VLiquidacion & ", " & VPagoLiquidacion & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraAportacionesRetirosMonedaNacional(Est As String)
    '*******************************************************************************************
    '*                                                                                         *
    '*     A P O R T A C I O N E S    Y    R E T I R O S    M O N E D A    N A C I O N A L     *
    '*                                                                                         *
    '*******************************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEAportacionesMonedaNacional.NoUsuarioDestino = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql2 = " AND SICAERetirosMonedaNacional.NoUsuarioOrigen = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Aportaciones de Moneda Nacional
    Set D1 = New ADODB.Recordset
    If Est = "A" Then
       Sql = "SELECT * FROM SICAEAportacionesMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "Estatus = 'A' AND " & _
                                                                "(FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                                 "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    Else
       Sql = "SELECT * FROM SICAEAportacionesMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                 "Estatus = 'C' AND " & _
                                                                "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                                 "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             If Est = "A" Then
                UpdateStatus NARANJA, "APORTACIONES MONEDA NACIONAL  ", Avance, Contador / Registros, True
             Else
                UpdateStatus NARANJA, "CANCELACIONES DE APORTACIONES MONEDA NACIONAL  ", Avance, Contador / Registros, True
             End If
             '----- Obtengo Motivo
             VMotivo = Left(DameMotivoAportacionRetiro(D1!Motivo, "APORTACION", "MN"), 20)
             '----- Obtengo Nombres de Sucursales
             VSucursalOrigen = DameNombreDatosSucursal(D1!NoSucursalOrigen)
             VSucursalDestino = DameNombreDatosSucursal(D1!NoSucursalDestino)
             '----- Determino Fecha de Movimiento
             If Est = "A" Then
                VFecha = D1!FechaAportacion
             Else
                VFecha = D1!FechaCancelacion
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NombreCategoriaPrestamo, Cliente, Autorizo, Motivo, Valor01, Estatus, Descripcion02, Valor02, Descripcion03, Descripcion04) " & _
                   "VALUES(" & D1!NoUsuarioDestino & ", '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & Format(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   VFecha & "', " & D1!FolioAportacion & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & VMotivo & "', '" & D1!Observacion & "', " & D1!Importe & ", 'A', '" & _
                   VSucursalDestino & "', " & D1!NoUsuarioOrigen & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & VSucursalOrigen & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Retiros de Moneda Nacional
    Set D1 = New ADODB.Recordset
    If Est = "A" Then
       Sql = "SELECT * FROM SICAERetirosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "Estatus = 'A' AND " & _
                                                           "(FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                            "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    Else
       Sql = "SELECT * FROM SICAERetirosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "Estatus = 'C' AND " & _
                                                           "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                            "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             If Est = "A" Then
                UpdateStatus NARANJA, "RETIROS MONEDA NACIONAL  ", Avance, Contador / Registros, True
             Else
                UpdateStatus NARANJA, "CANCELACIONES DE RETIROS MONEDA NACIONAL  ", Avance, Contador / Registros, True
             End If
             '----- Obtengo Motivo
             VMotivo = Left(DameMotivoAportacionRetiro(D1!Motivo, "RETIRO", "MN"), 20)
             '----- Obtengo Nombres de Sucursales
             VSucursalOrigen = DameNombreDatosSucursal(D1!NoSucursalOrigen)
             VSucursalDestino = DameNombreDatosSucursal(D1!NoSucursalDestino)
             '----- Determino Fecha de Movimiento
             If Est = "A" Then
                VFecha = D1!FechaRetiro
             Else
                VFecha = D1!FechaCancelacion
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NombreCategoriaPrestamo, Cliente, Autorizo, Motivo, Valor01, Estatus, Descripcion02, Valor02, Descripcion03, Descripcion04) " & _
                   "VALUES(" & D1!NoUsuarioDestino & ", '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & Format(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   VFecha & "', " & D1!FolioRetiro & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & VMotivo & "', '" & D1!Observacion & "', " & D1!Importe & ", 'R', '" & _
                   VSucursalOrigen & "', " & D1!NoUsuarioOrigen & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & VSucursalDestino & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraAportacionesRetirosDolares(Est As String)
    '**************************************************************************
    '*                                                                        *
    '*     A P O R T A C I O N E S    Y    R E T I R O S    D O L A R E S     *
    '*                                                                        *
    '**************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEAportacionesDolares.NoUsuarioDestino = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql2 = " AND SICAERetirosDolares.NoUsuarioOrigen = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Aportaciones de Dólares
    Set D1 = New ADODB.Recordset
    If Est = "A" Then
       Sql = "SELECT * FROM SICAEAportacionesDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Estatus = 'A' AND " & _
                                                         "(FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                          "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    Else
       Sql = "SELECT * FROM SICAEAportacionesDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Estatus = 'C' AND " & _
                                                         "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                          "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             If Est = "A" Then
                UpdateStatus NARANJA, "APORTACIONES DE DOLARES  ", Avance, Contador / Registros, True
             Else
                UpdateStatus NARANJA, "CANCELACIONES DE APORTACIONES DE DOLARES  ", Avance, Contador / Registros, True
             End If
             '----- Obtengo Motivo
             VMotivo = Left(DameMotivoAportacionRetiro(D1!Motivo, "APORTACION", "DLS"), 20)
             '----- Obtengo Nombres de Sucursales
             VSucursalOrigen = DameNombreDatosSucursal(D1!NoSucursalOrigen)
             VSucursalDestino = DameNombreDatosSucursal(D1!NoSucursalDestino)
             '----- Determino Fecha de Movimiento
             If Est = "A" Then
                VFecha = D1!FechaAportacion
             Else
                VFecha = D1!FechaCancelacion
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NombreCategoriaPrestamo, Cliente, Autorizo, Motivo, Valor01, Estatus, Descripcion02, Valor02, Descripcion03, Descripcion04) " & _
                   "VALUES(" & D1!NoUsuarioDestino & ", '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & Format(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   VFecha & "', " & D1!FolioAportacion & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & VMotivo & "', '" & D1!Observacion & "', " & D1!Importe & ", 'A', '" & _
                   VSucursalDestino & "', " & D1!NoUsuarioOrigen & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & VSucursalOrigen & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Retiros de Dólares
    Set D1 = New ADODB.Recordset
    If Est = "A" Then
       Sql = "SELECT * FROM SICAERetirosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Estatus = 'A' AND " & _
                                                    "(FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                     "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    Else
       Sql = "SELECT * FROM SICAERetirosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Estatus = 'C' AND " & _
                                                    "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                     "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             If Est = "A" Then
                UpdateStatus NARANJA, "RETIROS DE DOLARES  ", Avance, Contador / Registros, True
             Else
                UpdateStatus NARANJA, "CANCELACIONES DE RETIROS DE DOLARES  ", Avance, Contador / Registros, True
             End If
             '----- Obtengo Motivo
             VMotivo = Left(DameMotivoAportacionRetiro(D1!Motivo, "RETIRO", "DLS"), 20)
             '----- Obtengo Nombres de Sucursales
             VSucursalOrigen = DameNombreDatosSucursal(D1!NoSucursalOrigen)
             VSucursalDestino = DameNombreDatosSucursal(D1!NoSucursalDestino)
             '----- Determino Fecha de Movimiento
             If Est = "A" Then
                VFecha = D1!FechaRetiro
             Else
                VFecha = D1!FechaCancelacion
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, NombreCategoriaPrestamo, Cliente, Autorizo, Motivo, Valor01, Estatus, Descripcion02, Valor02, Descripcion03, Descripcion04) " & _
                   "VALUES(" & D1!NoUsuarioDestino & ", '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & Format(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   VFecha & "', " & D1!FolioRetiro & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & VMotivo & "', '" & D1!Observacion & "', " & D1!Importe & ", 'R', '" & _
                   VSucursalOrigen & "', " & D1!NoUsuarioOrigen & ", '" & DameUsuario(D1!NoUsuarioOrigen) & "', '" & VSucursalDestino & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCaptialRecuperadoAdjudicacion()
    '*********************************************************************************
    '*                                                                               *
    '*     C A P I T A L   R E C U P E R A D O   P O R   A D J U D I C A C I O N     *
    '*                                                                               *
    '*********************************************************************************
    '----- Capital Recuperado por Adjudicación
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletas.NoSucursal, SICAEBoletas.Estatus, SICAEBoletas.Folio, SICAEBoletas.TipoPrestamo, SICAEBoletas.FechaEnajenacion, SICAEBoletas.NoUsuario, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, SICAEMovimientosCaja.Capital, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.Importe " & _
          "FROM SICAEBoletas " & _
          "INNER JOIN SICAEMovimientosCaja ON SICAEBoletas.NoSucursal = SICAEMovimientosCaja.NoSucursal AND " & _
                                             "SICAEBoletas.Folio = SICAEMovimientosCaja.Folio " & _
          "WHERE SICAEBoletas.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletas.Estatus = 'EN' AND " & _
               "(SICAEBoletas.FechaEnajenacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletas.FechaEnajenacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CAPTIAL RECUPERADO POR ADJUDICACION  ", Avance, Contador / Registros, True
             If D1!Capital <> 0 Or D1!InteresCapitalizado <> 0 Then
                '----- Obtengo Descripciones
                VUsuario = DameUsuario(D1!NoUsuario)
                VCategoria = DameNombreCategoria(D1!NoCategoria)
                VCliente = DameNombreCliente(D1!NoCliente)
                '----- Valido Descripciones Vacias
                If Len(Trim(VUsuario)) = 0 Then VUsuario = "SIN USUARIO"
                If Len(Trim(VCategoria)) = 0 Then VCategoria = "SIN CATEGORIA"
                If Len(Trim(VCliente)) = 0 Then VCliente = "SIN CLIENTE"
                '----- Separo Valores de Pagos y de Tradicional
                If D1!TipoPrestamo = "PF" Then
                   '----- Pagos
                   PValores(1) = D1!Capital: PValores(2) = D1!InteresCapitalizado: PValores(3) = D1!Capital + D1!InteresCapitalizado: PValores(7) = 1
                   PValores(4) = 0: PValores(5) = 0: PValores(6) = 0: PValores(8) = 0
                Else
                   '----- Tradicional
                   PValores(1) = 0: PValores(2) = 0: PValores(3) = 0: PValores(7) = 0
                   PValores(4) = D1!Capital: PValores(5) = D1!InteresCapitalizado: PValores(6) = D1!Capital + D1!InteresCapitalizado: PValores(8) = 1
                End If
                '----- Inserto Datos en Buffer de Impresión
                Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, NombreCategoriaPrestamo, Folio, Cliente, CapitalPrestado, InteresPorCobrar, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08) " & _
                      "VALUES(" & D1!NoUsuario & ", '" & VUsuario & "', " & D1!NoCategoria & ", '" & VCategoria & "', " & D1!folio & ", '" & VCliente & "', " & D1!Capital & ", " & D1!InteresCapitalizado & ", '" & Format(Mid(D1!FechaEnajenacion, 7, 2) + "/" + Mid(D1!FechaEnajenacion, 5, 2) + "/" + Mid(D1!FechaEnajenacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaEnajenacion & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                      PValores(1) & ", " & PValores(2) & ", " & PValores(3) & ", " & PValores(4) & ", " & PValores(5) & ", " & PValores(6) & ", " & PValores(7) & ", " & PValores(8) & ")"
                SBUFFER.Execute (Sql)
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraGastosGenerales()
    '********************************************
    '*                                          *
    '*     G A S T O S    G E N E R A L E S     *
    '*                                          *
    '********************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Gastos Generales NO POR COMPROBAR
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Estatus = 'A' AND " & _
                                                   "GastoPorComprobar = 0 AND " & _
                                                  "(FechaGasto >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                   "FechaGasto <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "GASTOS GENERALES  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion01, NoPago, Cliente, Estatus, Valor01, Descripcion02, Descripcion03, Descripcion04, IVA, FolioBoleta, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaGasto, 7, 2) + "/" + Mid(D1!FechaGasto, 5, 2) + "/" + Mid(D1!FechaGasto, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaGasto & "', " & _
                   D1!FolioGasto & ", '" & D1!Observacion & "', " & D1!NoConcepto & ", '" & DameConceptoFlujoCaja(D1!NoConcepto) & "', '" & IIf(D1!GastoPorComprobar = 1, "SI", "NO") & "', " & D1!Importe & ", '" & D1!Recibido & "', '" & _
                   D1!Entregado & "', '" & D1!Autorizo & "', " & IvaGLOBAL & ", " & D1!FolioGXC & ", '" & D1!HoraGasto & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Gastos Generales SOLO POR COMPROBAR
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Estatus = 'A' AND " & _
                                                   "GastoPorComprobar = 1 " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "GASTOS GENERALES POR COMPROBAR  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion01, NoPago, Cliente, Estatus, Valor01, Descripcion02, Descripcion03, Descripcion04, IVA, FolioBoleta, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaGasto, 7, 2) + "/" + Mid(D1!FechaGasto, 5, 2) + "/" + Mid(D1!FechaGasto, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaGasto & "', " & _
                   D1!FolioGasto & ", '" & D1!Observacion & "', " & D1!NoConcepto & ", '" & DameConceptoFlujoCaja(D1!NoConcepto) & "', '" & IIf(D1!GastoPorComprobar = 1, "SI", "NO") & "', " & D1!Importe & ", '" & D1!Recibido & "', '" & _
                   D1!Entregado & "', '" & D1!Autorizo & "', " & IvaGLOBAL & ", " & D1!FolioGXC & ", '" & D1!HoraGasto & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesGastosGenerales()
    '********************************************************************************
    '*                                                                              *
    '*     C A N C E L A C I O N E S    D E    G A S T O S    G E N E R A L E S     *
    '*                                                                              *
    '********************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Gastos Generales
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Estatus = 'C' AND " & _
                                                  "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                   "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE GASTOS GENERALES  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion01, NoPago, Cliente, Estatus, Valor01, Descripcion02, Descripcion03, Descripcion04, IVA, FolioBoleta) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', " & D1!FolioGasto & ", '" & D1!Observacion & "', " & D1!NoConcepto & ", '" & DameConceptoFlujoCaja(D1!NoConcepto) & "', '" & IIf(D1!GastoPorComprobar = 1, "SI", "NO") & "', " & D1!Importe & ", '" & D1!Recibido & "', '" & D1!Entregado & "', '" & D1!Autorizo & "', " & IvaGLOBAL & ", " & D1!FolioGXC & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraEntradasCaja()
    '*******************************************
    '*                                         *
    '*     E N T R A D A S    A    C A J A     *
    '*                                         *
    '*******************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Entradas a Caja
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                      "Estatus = 'A' AND " & _
                                                     "(FechaEntrada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                      "FechaEntrada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "ENTRADAS A CAJA  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion01, NoPago, Cliente, Valor01, Descripcion02, Descripcion03, Descripcion04, IVA, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaEntrada, 7, 2) + "/" + Mid(D1!FechaEntrada, 5, 2) + "/" + Mid(D1!FechaEntrada, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   D1!FechaEntrada & "', " & D1!FolioEntrada & ", '" & D1!Observacion & "', " & D1!NoConcepto & ", '" & DameConceptoFlujoCaja(D1!NoConcepto) & "', " & D1!Importe & ", '" & D1!Recibido & "', '" & _
                   D1!Entregado & "', '" & D1!Autorizo & "', " & IvaGLOBAL & ", '" & D1!HoraEntrada & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesEntradasCaja()
    '*******************************************************************************
    '*                                                                             *
    '*     C A N C E L A C I O N E S    D E    E N T R A D A S    A    C A J A     *
    '*                                                                             *
    '*******************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Entradas a Caja
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                      "Estatus = 'C' AND " & _
                                                     "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                      "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE ENTRADAS A CAJA  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion01, NoPago, Cliente, Valor01, Descripcion02, Descripcion03, Descripcion04, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', " & D1!FolioEntrada & ", '" & D1!Observacion & "', " & D1!NoConcepto & ", '" & DameConceptoFlujoCaja(D1!NoConcepto) & "', " & D1!Importe & ", '" & D1!Recibido & "', '" & D1!Entregado & "', '" & D1!Autorizo & "', " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraSalidasCaja()
    '*******************************************
    '*                                         *
    '*     S A L I D A S    D E    C A J A     *
    '*                                         *
    '*******************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Salidas de Caja
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosSalidasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Estatus = 'A' AND " & _
                                                    "(FechaSalida >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                     "FechaSalida <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "SALIDAS DE CAJA  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion01, NoPago, Cliente, Valor01, Descripcion02, Descripcion03, Descripcion04, IVA, Descripcion07) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaSalida, 7, 2) + "/" + Mid(D1!FechaSalida, 5, 2) + "/" + Mid(D1!FechaSalida, 1, 4), "dd-mmm-yyyy") & "', '" & _
                   D1!FechaSalida & "', " & D1!FolioSalida & ", '" & D1!Observacion & "', " & D1!NoConcepto & ", '" & DameConceptoFlujoCaja(D1!NoConcepto) & "', " & D1!Importe & ", '" & D1!Recibido & "', '" & _
                   D1!Entregado & "', '" & D1!Autorizo & "', " & IvaGLOBAL & ", '" & D1!HoraSalida & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesSalidasCaja()
    '*******************************************************************************
    '*                                                                             *
    '*     C A N C E L A C I O N E S    D E    S A L I D A S    D E    C A J A     *
    '*                                                                             *
    '*******************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Salidas de Caja
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEGastosSalidasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Estatus = 'C' AND " & _
                                                    "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                     "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE SALIDAS DE CAJA  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion01, NoPago, Cliente, Valor01, Descripcion02, Descripcion03, Descripcion04, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', " & D1!FolioSalida & ", '" & D1!Observacion & "', " & D1!NoConcepto & ", '" & DameConceptoFlujoCaja(D1!NoConcepto) & "', " & D1!Importe & ", '" & D1!Recibido & "', '" & D1!Entregado & "', '" & D1!Autorizo & "', " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraDolares()
    '*********************************************************
    '*                                                       *
    '*     M O V I M I E N T O S    D E    D O L A R E S     *
    '*                                                       *
    '*********************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Movimientos de Dólares
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Estatus = 'A' AND " & _
                                          "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "MOVIMIENTOS DE DOLARES  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion02, Valor01, Valor02, Valor03, Descripcion03) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!Fecha, 7, 2) + "/" + Mid(D1!Fecha, 5, 2) + "/" + Mid(D1!Fecha, 1, 4), "dd-mmm-yyyy") & "', '" & D1!Fecha & "', " & D1!folio & ", '" & IIf(D1!TipoMovimiento = 1, "COMPRA", "VENTA") & "', " & D1!CantidadDolares & ", " & D1!TipoCambioPromedio & ", " & D1!CantidadPesos & ", '" & DameUsuario(D1!NoUsuarioCotizacion) & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesDolares()
    '*************************************************************
    '*                                                           *
    '*     C A N C E L A C I O N E S    D E    D O L A R E S     *
    '*                                                           *
    '*************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Movimientos de Dólares
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Estatus = 'C' AND " & _
                                          "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE DOLARES  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Descripcion02, Valor01, Valor02, Valor03, Descripcion03) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', " & D1!folio & ", '" & IIf(D1!TipoMovimiento = 1, "COMPRA", "VENTA") & "', " & D1!CantidadDolares & ", " & D1!TipoCambioPromedio & ", " & D1!CantidadPesos & ", '" & DameUsuario(D1!NoUsuarioCancelacion) & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraComprasOroPlata()
    '***********************************************************
    '*                                                         *
    '*     C O M P R A S    D E    O R O    Y    P L A T A     *
    '*                                                         *
    '***********************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Compras de Oro y Plata
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEOroPlataGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Estatus IN ('V', 'S') AND " & _
                                                  "(FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                   "FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRAS DE ORO Y PLATA  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Cliente, InteresOriginal, CapitalPrestado, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & D1!folio & ", '" & D1!Cliente & "', " & D1!NoBolsa & ", " & D1!Total & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesComprasOroPlata()
    '***************************************************
    '*                                                 *
    '*     CANCELACIONES DE COMPRAS DE ORO Y PLATA     *
    '*                                                 *
    '***************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Compras de Oro y Plata
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEOroPlataGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Estatus = 'C' AND " & _
                                                  "(FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                   "FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE COMPRAS DE ORO Y PLATA  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, Cliente, InteresOriginal, CapitalPrestado, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', " & D1!folio & ", '" & D1!Cliente & "', " & D1!NoBolsa & ", " & D1!Total & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCorteDolaresBillete()
    '***********************************************************************
    '*                                                                     *
    '*     C O R T E    D E    D O L A R E S    P O R    B I L L E T E     *
    '*                                                                     *
    '***********************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEAportacionesDolares.NoUsuarioDestino = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql2 = " AND SICAERetirosDolares.NoUsuarioOrigen = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql3 = " AND SICAEDolares.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Inicializo Valores}
    For I = 1 To 6
        For J = 1 To 4
            VDolares(I, J) = 0
            TDolares(J) = 0
        Next J
    Next I
    '----- Aportaciones de Dólares
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEAportacionesDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                       "Estatus = 'A' AND " & _
                                                      "(FechaAportacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                       "FechaAportacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "APORTACIONES DOLARES  ", Avance, Contador / Registros, True
             '----- Acumulo Aportaciones
             VDolares(1, 1) = VDolares(1, 1) + D1!B1
             VDolares(2, 1) = VDolares(2, 1) + D1!B5
             VDolares(3, 1) = VDolares(3, 1) + D1!B10
             VDolares(4, 1) = VDolares(4, 1) + D1!B20
             VDolares(5, 1) = VDolares(5, 1) + D1!B50
             VDolares(6, 1) = VDolares(6, 1) + D1!B100
             TDolares(1) = TDolares(1) + D1!Importe
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO CorteDolaresBilleteBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, TipoMovimiento, Descripcion, FolioInicial, FolioFinal, TotalDolares, V1, V5, V10, V20, V50, V100) " & _
                   "VALUES(" & D1!NoUsuarioDestino & ", '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & Format(Mid(D1!FechaAportacion, 7, 2) + "/" + Mid(D1!FechaAportacion, 5, 2) + "/" + Mid(D1!FechaAportacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaAportacion & "', 1, 'APORTACIONES', " & _
                   D1!FolioAportacion & ", 0, " & D1!Importe & ", " & D1!B1 & ", " & D1!B5 & ", " & D1!B10 & ", " & D1!B20 & ", " & D1!B50 & ", " & D1!B100 & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Retiros de Dólares
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAERetirosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                  "Estatus = 'A' AND " & _
                                                 "(FechaRetiro >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                                  "FechaRetiro <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "RETIROS DOLARES  ", Avance, Contador / Registros, True
             '----- Acumulo Retiros
             VDolares(1, 2) = VDolares(1, 2) + D1!B1
             VDolares(2, 2) = VDolares(2, 2) + D1!B5
             VDolares(3, 2) = VDolares(3, 2) + D1!B10
             VDolares(4, 2) = VDolares(4, 2) + D1!B20
             VDolares(5, 2) = VDolares(5, 2) + D1!B50
             VDolares(6, 2) = VDolares(6, 2) + D1!B100
             TDolares(2) = TDolares(2) + D1!Importe
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO CorteDolaresBilleteBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, TipoMovimiento, Descripcion, FolioInicial, FolioFinal, TotalDolares, V1, V5, V10, V20, V50, V100) " & _
                   "VALUES(" & D1!NoUsuarioDestino & ", '" & DameUsuario(D1!NoUsuarioDestino) & "', '" & Format(Mid(D1!FechaRetiro, 7, 2) + "/" + Mid(D1!FechaRetiro, 5, 2) + "/" + Mid(D1!FechaRetiro, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaRetiro & "', 2, 'RETIROS', " & _
                   D1!FolioRetiro & ", 0, " & D1!Importe & ", " & D1!B1 & ", " & D1!B5 & ", " & D1!B10 & ", " & D1!B20 & ", " & D1!B50 & ", " & D1!B100 & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Compras de Dólares
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Estatus = 'A' AND " & _
                                           "TipoMovimiento = 1 AND " & _
                                          "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql3
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COMPRAS DE DOLARES  ", Avance, Contador / Registros, True
             '----- Acumulo Compras
             VDolares(1, 3) = VDolares(1, 3) + D1!B1
             VDolares(2, 3) = VDolares(2, 3) + D1!B5
             VDolares(3, 3) = VDolares(3, 3) + D1!B10
             VDolares(4, 3) = VDolares(4, 3) + D1!B20
             VDolares(5, 3) = VDolares(5, 3) + D1!B50
             VDolares(6, 3) = VDolares(6, 3) + D1!B100
             TDolares(3) = TDolares(3) + D1!CantidadDolares
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO CorteDolaresBilleteBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, TipoMovimiento, Descripcion, FolioInicial, TotalDolares, V1, V5, V10, V20, V50, V100) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!Fecha, 7, 2) + "/" + Mid(D1!Fecha, 5, 2) + "/" + Mid(D1!Fecha, 1, 4), "dd-mmm-yyyy") & "', '" & D1!Fecha & "', 3, 'COMPRAS', " & _
                   D1!folio & ", " & D1!CantidadDolares & ", " & D1!B1 & ", " & D1!B5 & ", " & D1!B10 & ", " & D1!B20 & ", " & D1!B50 & ", " & D1!B100 & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Ventas de Dólares
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Estatus = 'A' AND " & _
                                           "TipoMovimiento = 2 AND " & _
                                          "(Fecha >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                                           "Fecha <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql3
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "VENTAS DE DOLARES  ", Avance, Contador / Registros, True
             '----- Acumulo Ventas
             VDolares(1, 4) = VDolares(1, 4) + D1!B1
             VDolares(2, 4) = VDolares(2, 4) + D1!B5
             VDolares(3, 4) = VDolares(3, 4) + D1!B10
             VDolares(4, 4) = VDolares(4, 4) + D1!B20
             VDolares(5, 4) = VDolares(5, 4) + D1!B50
             VDolares(6, 4) = VDolares(6, 4) + D1!B100
             TDolares(4) = TDolares(4) + D1!CantidadDolares
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO CorteDolaresBilleteBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, TipoMovimiento, Descripcion, FolioInicial, TotalDolares, V1, V5, V10, V20, V50, V100) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!Fecha, 7, 2) + "/" + Mid(D1!Fecha, 5, 2) + "/" + Mid(D1!Fecha, 1, 4), "dd-mmm-yyyy") & "', '" & D1!Fecha & "', 4, 'VENTAS', " & _
                   D1!folio & ", " & D1!CantidadDolares & ", " & D1!B1 & ", " & D1!B5 & ", " & D1!B10 & ", " & D1!B20 & ", " & D1!B50 & ", " & D1!B100 & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Inserto Totales de Dólares por Billete e Importe
    Sql = "INSERT INTO CorteDolaresBilleteTotalesBUFFER(VA1, VA5, VA10, VA20, VA50, VA100, VR1, VR5, VR10, VR20, VR50, VR100, VC1, VC5, VC10, VC20, VC50, VC100, VV1, VV5, VV10, VV20, VV50, VV100, TA, TR, TC, TV) " & _
          "VALUES(" & VDolares(1, 1) & ", " & VDolares(2, 1) & ", " & VDolares(3, 1) & ", " & VDolares(4, 1) & ", " & VDolares(5, 1) & ", " & VDolares(6, 1) & ", " & _
          VDolares(1, 2) & ", " & VDolares(2, 2) & ", " & VDolares(3, 2) & ", " & VDolares(4, 2) & ", " & VDolares(5, 2) & ", " & VDolares(6, 2) & ", " & _
          VDolares(1, 3) & ", " & VDolares(2, 3) & ", " & VDolares(3, 3) & ", " & VDolares(4, 3) & ", " & VDolares(5, 3) & ", " & VDolares(6, 3) & ", " & _
          VDolares(1, 4) & ", " & VDolares(2, 4) & ", " & VDolares(3, 4) & ", " & VDolares(4, 4) & ", " & VDolares(5, 4) & ", " & VDolares(6, 4) & ", " & _
          TDolares(1) & ", " & TDolares(2) & ", " & TDolares(3) & ", " & TDolares(4) & ")"
    SBUFFER.Execute (Sql)
End Sub
Private Sub GeneraCancelacionesLiquidaciones()
    '**************************************************
    '*                                                *
    '*     CANCELACIONES DE LIQUIDACIONES TOTALES     *
    '*                                                *
    '**************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
       Sql3 = " AND SICAEPagosAcumulados.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Comisiones por Liquidaciones Totales
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, " & _
                    "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.NoUsuario, " & _
                    "SICAEMovimientosCaja.Estatus AS EstatusMovimiento, SICAEBoletas.NoCategoria, SICAEBoletas.NoCliente, " & _
                    "SICAEBoletas.Estatus AS EstatusSICAE, SICAEPagosFijos.Estatus AS EstatusBoleta, SICAEPagosFijos.PAdministracion, " & _
                    "SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, SICAEPagosFijos.PIvaInteres, SICAEBoletas.FechaBoleta " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.Estatus = 'FA' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, " & _
                    "SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.NoUsuario, " & _
                    "SICAEMovimientosCaja.Estatus AS EstatusMovimiento, SICAEBoletas.NoCategoria, SICAEBoletas.NoCliente, " & _
                    "SICAEBoletas.Estatus AS EstatusSICAE, SICAEPagosFijos.Estatus AS EstatusBoleta, SICAEPagosFijos.PAdministracion, " & _
                    "SICAEPagosFijos.PCustodia, SICAEPagosFijos.PInteresDividido, SICAEPagosFijos.PIvaInteres, SICAEBoletas.FechaBoleta " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'PC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.Estatus = 'FA' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES LIQUIDACIONES TOTALES  ", Avance, Contador / Registros, True
             '----- Obtengo Fecha
             VFecha = Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy")
             '----- Obtengo Intereses
             VInteres = Val(Format(D1!PAdministracion + D1!PCustodia + D1!PInteresDividido, "00000000000000.00"))
             VIvaInteres = Val(Format(D1!PIvaInteres, "00000000000000.00"))
             '----- Valido Cambio de I.V.A.
             If Val(D1!FechaBoleta) <= 20131231 Then
                '----- Cambio Interes al 16%
                VTotal = Val(Format(VInteres + VIvaInteres, "00000000000000.00"))
                VInteres = Val(Format(VTotal / 1.16, "00000000000000.00"))
                VIvaInteres = Val(Format(VTotal - VInteres, "00000000000000.00"))
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Folio, NoPago, Fecha, FechaOrden, Cliente, InteresPorCobrar, IVAInteresPorCobrar, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', " & D1!folio & ", " & D1!NoPago & ", '" & VFecha & "', '" & _
                   D1!FechaMovimiento & "', '" & DameNombreCliente(D1!NoCliente) & "', " & VInteres & ", " & VIvaInteres & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesReestructuraPrestamo()
    '********************************************************************
    '*                                                                  *
    '*     CANCELACIONES DE COMISIONES POR REESTRUCUTRA DE PRESTAMO     *
    '*                                                                  *
    '********************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Comisiones por ReEstructura de Préstamo
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusMovimiento, SICAEBoletas.NoCategoria, SICAEBoletas.NoCliente, SICAEPagosFijos.Estatus AS EstatusBoleta " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosFijos.Estatus = 'LV' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "(SICAEMovimientosCaja.FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusMovimiento, SICAEBoletas.NoCategoria, SICAEBoletas.NoCliente, SICAEPagosFijos.Estatus AS EstatusBoleta " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                         "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosFijos.Estatus = 'LV' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "(SICAEMovimientosCaja.FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES REESTRUCUTRA DE PRESTAMO  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Folio, NoPago, Fecha, FechaOrden, Cliente, InteresPorCobrar, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', " & D1!folio & ", " & D1!NoPago & ", '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', '" & DameNombreCliente(D1!NoCliente) & "', " & D1!InteresCapitalizado & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesAbonoCapital()
    '********************************************************************
    '*                                                                  *
    '*     CANCELACIONES DE COMISIONES POR ABONO A CAPITAL DE PAGOS     *
    '*                                                                  *
    '********************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEMovimientosCaja.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cancelaciones de Comisiones por Abono a Capital
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusMovimiento, SICAEBoletas.NoCategoria, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusSICAE, SICAEPagosFijos.Estatus AS EstatusBoleta " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'AC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "(SICAEMovimientosCaja.FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, SICAEMovimientosCaja.InteresCapitalizado, SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusMovimiento, SICAEBoletas.NoCategoria, SICAEBoletas.NoCliente, SICAEBoletas.Estatus AS EstatusSICAE, SICAEPagosFijos.Estatus AS EstatusBoleta " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEPagosFijos ON SICAEMovimientosCaja.NoSucursal = SICAEPagosFijos.NoSucursal AND " & _
                                           "SICAEMovimientosCaja.Folio = SICAEPagosFijos.Folio AND " & _
                                           "SICAEMovimientosCaja.NoPago = SICAEPagosFijos.NoPago " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento = 2 AND " & _
                   "SICAEPagosFijos.Estatus = 'AC' AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                  "(SICAEMovimientosCaja.FechaCancelacion >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaCancelacion <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES ABONO A CAPTIAL PAGOS  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Folio, NoPago, Fecha, FechaOrden, Cliente, InteresPorCobrar, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', " & D1!folio & ", " & D1!NoPago & ", '" & Format(Mid(D1!FechaCancelacion, 7, 2) + "/" + Mid(D1!FechaCancelacion, 5, 2) + "/" + Mid(D1!FechaCancelacion, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelacion & "', '" & DameNombreCliente(D1!NoCliente) & "', " & D1!InteresCapitalizado & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesPlanPago()
    '**************************************************************************
    '*                                                                        *
    '*     CANCELACIONES DE CAPITAL Y COMISION POR CAMBIO DE PLAN DE PAGO     *
    '*                                                                        *
    '**************************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEBoletasCanceladasVirtual.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cambios de Plan de Pago
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasCanceladasVirtual.NoSucursal, SICAEBoletasCanceladasVirtual.FolioCancelada, SICAEBoletasCanceladasVirtual.FechaCancelada, SICAEBoletasCanceladasVirtual.HoraCancelada, SICAEBoletasCanceladasVirtual.FolioOriginal, SICAEBoletasCanceladasVirtual.FolioNuevo, SICAEBoletasCanceladasVirtual.Prestamo, SICAEBoletasCanceladasVirtual.ComisionOriginal, SICAEBoletasCanceladasVirtual.ValorProporcional, SICAEBoletasCanceladasVirtual.ComisionReal, SICAEBoletasCanceladasVirtual.NoUsuario, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, SICAEBoletasCanceladasVirtual.Estatus " & _
          "FROM SICAEBoletasCanceladasVirtual " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasCanceladasVirtual.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasCanceladasVirtual.FolioOriginal = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasCanceladasVirtual.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasCanceladasVirtual.Estatus = 'A' AND " & _
               "(SICAEBoletasCanceladasVirtual.FechaCancelada >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasCanceladasVirtual.FechaCancelada <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES CAMBIO PLAN PAGO  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, FolioBoleta, NoPago, Cliente, Prestamo, InteresORIGINAL, InteresNUEVO, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaCancelada, 7, 2) + "/" + Mid(D1!FechaCancelada, 5, 2) + "/" + Mid(D1!FechaCancelada, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCancelada & "', " & D1!FolioCancelada & ", " & D1!FolioOriginal & ", " & D1!FolioNuevo & ", '" & DameNombreCliente(D1!NoCliente) & "', " & D1!Prestamo & ", " & D1!ComisionReal & ", " & D1!ValorProporcional & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionesCambiateTradicional()
    '******************************************************************
    '*                                                                *
    '*     CANCELACIONES DE COMISIONES POR CAMBIATE A TRADICIONAL     *
    '*                                                                *
    '******************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEBoletasCambiateTradicional.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Cambios de Plan de Pago
    Set D1 = New ADODB.Recordset
    Sql = "SELECT SICAEBoletasCambiateTradicional.NoSucursal, SICAEBoletasCambiateTradicional.FolioCambiate, SICAEBoletasCambiateTradicional.FechaCambiate, SICAEBoletasCambiateTradicional.HoraCambiate, SICAEBoletasCambiateTradicional.FolioBoleta, SICAEBoletasCambiateTradicional.PrestamoOriginal, SICAEBoletasCambiateTradicional.ComisionOriginal, SICAEBoletasCambiateTradicional.PrestamoNuevo, SICAEBoletasCambiateTradicional.ComisionProporcional, SICAEBoletasCambiateTradicional.ComisionReal, SICAEBoletasCambiateTradicional.CapitalCancelar, SICAEBoletasCambiateTradicional.NoUsuario, SICAEBoletas.NoCliente, SICAEBoletas.NoCategoria, SICAEBoletasCambiateTradicional.Estatus " & _
          "FROM SICAEBoletasCambiateTradicional " & _
          "INNER JOIN SICAEBoletas ON SICAEBoletasCambiateTradicional.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                     "SICAEBoletasCambiateTradicional.FolioBoleta = SICAEBoletas.Folio " & _
          "WHERE SICAEBoletasCambiateTradicional.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                "SICAEBoletasCambiateTradicional.Estatus = 'A' AND " & _
               "(SICAEBoletasCambiateTradicional.FechaCambiate >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                "SICAEBoletasCambiateTradicional.FechaCambiate <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1 & Sql2
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES CAMBIATE A TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, Fecha, FechaOrden, Folio, FolioBoleta, Cliente, InteresOriginal, InteresPorCobrar, CapitalPrestado, InteresNUEVO, CapitalRecuperado, IVA) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', '" & Format(Mid(D1!FechaCambiate, 7, 2) + "/" + Mid(D1!FechaCambiate, 5, 2) + "/" + Mid(D1!FechaCambiate, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaCambiate & "', " & D1!FolioCambiate & ", " & D1!FolioBoleta & ", '" & DameNombreCliente(D1!NoCliente) & "', " & D1!PrestamoOriginal & ", " & D1!ComisionOriginal & ", " & D1!CapitalCancelar & ", " & D1!ComisionProporcional & ", " & D1!ComisionReal & ", " & IvaGLOBAL & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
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
    DValores(16) = "MONEDAS 2 PESOS:"
    DValores(17) = "MONEDAS 2.5 PESOS:"
    DValores(18) = "MONEDAS 5 PESOS:"
    DValores(19) = "MONEDAS 10 PESOS:"
    DValores(20) = "MONEDAS 20 PESOS:"
    DValores(21) = "MONEDAS 50 PESOS:"
    DPValores(1) = "LEY 500:"
    DPValores(2) = "LEY 720:"
    DPValores(3) = "LEY 900:"
    DPValores(4) = "LEY 925:"
    DPValores(5) = "LEY 999:"
    DPValores(6) = "JOYERIA 925:"
    DValores(22) = "LEY 500:"
    DValores(23) = "LEY 720:"
    DValores(24) = "LEY 900:"
    DValores(25) = "LEY 925:"
    DValores(26) = "LEY 999:"
    DValores(27) = "JOYERIA 925:"
End Sub
Private Sub GeneraAbonitos()
    '***************************
    '*                         *
    '*     A B O N I T O S     *
    '*                         *
    '***************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEPagosAcumulados.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Abonitos
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioMovimiento, SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.ImporteReal, " & _
             "SICAEPagosAcumulados.Estatus, SICAEPagosAcumulados.TipoRecargo, SICAEPagosAcumulados.NoUsuario, SICAECatalogoClientes.NombreCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCategoria " & _
             "FROM (SICAEPagosAcumulados " & _
             "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosAcumulados.TipoPago IN (20) AND " & _
                   "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                  "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    Else
       Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioMovimiento, SICAEPagosAcumulados.FechaMovimiento, SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, SICAEPagosAcumulados.ImporteReal, " & _
             "SICAEPagosAcumulados.Estatus, SICAEPagosAcumulados.TipoRecargo, SICAEPagosAcumulados.NoUsuario, SICAECatalogoClientes.NombreCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCategoria " & _
             "FROM SICAEPagosAcumulados " & _
             "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosAcumulados.TipoPago IN (20) AND " & _
                   "SICAEPagosAcumulados.Estatus = 'A' AND " & _
                  "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "ABONITOS    ", Avance, Contador / Registros, True
             '----- Separo Valores de Pagos y de Tradicional
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                PValores(1) = D1!ImportePagado: PValores(7) = 1
                PValores(4) = 0: PValores(8) = 0
             Else
                '----- Tradicional
                PValores(1) = 0: PValores(7) = 0
                PValores(4) = D1!ImportePagado: PValores(8) = 1
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, Folio, Cliente, CapitalPrestado, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor04, Valor07, Valor08) " & _
                   "VALUES(" & D1!NoUsuario & ", '" & DameUsuario(D1!NoUsuario) & "', " & D1!FolioMovimiento & ", " & D1!FolioBoleta & ", '" & D1!NombreCliente & "', " & D1!ImportePagado & ", '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(4) & ", " & PValores(7) & ", " & PValores(8) & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub GeneraCancelacionAbonitos()
    '***************************************************************
    '*                                                             *
    '*     C A N C E L A C I O N E S    D E    A B O N I T O S     *
    '*                                                             *
    '***************************************************************
    '----- Valido Usuario
    If Usuario.Text <> "TODOS" Then
       Sql1 = " AND SICAEPagosAcumulados.NoUsuario = " & DameNumeroUsuario(Usuario.Text) & " "
    End If
    '----- Abonitos
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioMovimiento, SICAEPagosAcumulados.FechaMovimiento, " & _
                    "SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, " & _
                    "SICAEPagosAcumulados.ImporteReal, SICAEPagosAcumulados.Estatus, SICAEPagosAcumulados.TipoRecargo, " & _
                    "SICAEPagosAcumulados.NoUsuario, SICAECatalogoClientes.NombreCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCategoria, " & _
                    "SICAEPagosAcumulados.NoUsuarioCambio, SICAEPagosAcumulados.MotivoCambio " & _
             "FROM (SICAEPagosAcumulados " & _
             "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio) " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosAcumulados.TipoPago IN (20) AND " & _
                   "SICAEPagosAcumulados.Estatus = 'C' AND " & _
                  "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    Else
       Sql = "SELECT SICAEPagosAcumulados.NoSucursal, SICAEPagosAcumulados.FolioMovimiento, SICAEPagosAcumulados.FechaMovimiento, " & _
                    "SICAEPagosAcumulados.FolioBoleta, SICAEPagosAcumulados.TipoPago, SICAEPagosAcumulados.ImportePagado, " & _
                    "SICAEPagosAcumulados.ImporteReal, SICAEPagosAcumulados.Estatus, SICAEPagosAcumulados.TipoRecargo, " & _
                    "SICAEPagosAcumulados.NoUsuario, SICAECatalogoClientes.NombreCliente, SICAEBoletas.TipoPrestamo, SICAEBoletas.NoCategoria, " & _
                    "SICAEPagosAcumulados.NoUsuarioCambio, SICAEPagosAcumulados.MotivoCambio " & _
             "FROM SICAEPagosAcumulados " & _
             "INNER JOIN SICAEBoletas ON SICAEPagosAcumulados.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEPagosAcumulados.FolioBoleta = SICAEBoletas.Folio " & _
             "INNER JOIN SICAECatalogoClientes ON SICAEBoletas.NoCliente = SICAECatalogoClientes.NoCliente " & _
             "WHERE SICAEPagosAcumulados.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEPagosAcumulados.TipoPago IN (20) AND " & _
                   "SICAEPagosAcumulados.Estatus = 'C' AND " & _
                  "(SICAEPagosAcumulados.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEPagosAcumulados.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "') " & Sql1
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "CANCELACIONES DE ABONITOS    ", Avance, Contador / Registros, True
             '----- Separo Valores de Pagos y de Tradicional
             If D1!TipoPrestamo = "PF" Then
                '----- Pagos
                PValores(1) = D1!ImportePagado: PValores(7) = 1
                PValores(4) = 0: PValores(8) = 0
             Else
                '----- Tradicional
                PValores(1) = 0: PValores(7) = 0
                PValores(4) = D1!ImportePagado: PValores(8) = 1
             End If
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO ReporteMovimientosBUFFER(NoUsuario, NombreUsuario, NoCategoriaPrestamo, Folio, Cliente, CapitalPrestado, Fecha, FechaOrden, IVA, Motivo, Valor01, Valor04, Valor07, Valor08, Descripcion02) " & _
                   "VALUES(" & D1!NoUsuarioCambio & ", '" & DameUsuario(D1!NoUsuarioCambio) & "', " & D1!FolioMovimiento & ", " & D1!FolioBoleta & ", '" & D1!NombreCliente & "', " & D1!ImportePagado & ", '" & Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy") & "', '" & D1!FechaMovimiento & "', " & IvaGLOBAL & ", '" & D1!TipoPrestamo & "', " & _
                   PValores(1) & ", " & PValores(4) & ", " & PValores(7) & ", " & PValores(8) & ", '" & D1!MotivoCambio & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub

