VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form MBCapturaPrestamosTradicional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Préstamos Tradicional"
   ClientHeight    =   9780
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12705
   Icon            =   "SisCasaEmpeño0201.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9780
   ScaleWidth      =   12705
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FBrillantes 
      Height          =   855
      Left            =   1920
      TabIndex        =   103
      Top             =   9840
      Visible         =   0   'False
      Width           =   795
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   23
         Left            =   1140
         TabIndex        =   26
         Top             =   900
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   25
         Left            =   1140
         TabIndex        =   28
         Top             =   1260
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   27
         Left            =   1140
         TabIndex        =   30
         Top             =   1620
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   29
         Left            =   1140
         TabIndex        =   32
         Top             =   1980
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   31
         Left            =   1140
         TabIndex        =   34
         Top             =   2340
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   33
         Left            =   1140
         TabIndex        =   36
         Top             =   2700
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   24
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   27
         Top             =   900
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   26
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   29
         Top             =   1260
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   28
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   31
         Top             =   1620
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   30
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   33
         Top             =   1980
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   32
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   35
         Top             =   2340
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   34
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   37
         Top             =   2700
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   1695
         Index           =   35
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   43
         Top             =   3420
         Width           =   5835
      End
      Begin VB.Label Label63 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "B R I L L A N T E S"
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
         Left            =   120
         TabIndex        =   112
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label62 
         Caption         =   "Quilates:"
         Height          =   195
         Left            =   120
         TabIndex        =   111
         Top             =   2760
         Width           =   1035
      End
      Begin VB.Label Label61 
         Caption         =   "10 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   110
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label60 
         Caption         =   "14 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   109
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label59 
         Caption         =   "18 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   108
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label Label58 
         Caption         =   "Descripción Adicional:"
         Height          =   195
         Left            =   120
         TabIndex        =   107
         Top             =   3120
         Width           =   5835
      End
      Begin VB.Label Label57 
         Caption         =   "Platino:"
         Height          =   195
         Left            =   120
         TabIndex        =   106
         Top             =   2400
         Width           =   1035
      End
      Begin VB.Label Label56 
         Alignment       =   2  'Center
         Caption         =   "D e s c r i p c i ó n"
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
         Height          =   195
         Left            =   1860
         TabIndex        =   105
         Top             =   660
         Width           =   4095
      End
      Begin VB.Label Label54 
         Caption         =   "Plata Paladio:"
         Height          =   195
         Left            =   120
         TabIndex        =   104
         Top             =   2040
         Width           =   1095
      End
   End
   Begin VB.Frame FAparatos 
      Height          =   1035
      Left            =   2940
      TabIndex        =   195
      Top             =   9960
      Visible         =   0   'False
      Width           =   975
      Begin VB.CommandButton ConsultaCatalogoAparatos 
         Caption         =   "Catálogo Aparatos"
         Height          =   1155
         Left            =   180
         Picture         =   "SisCasaEmpeño0201.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   212
         TabStop         =   0   'False
         ToolTipText     =   "Despliega Catálogo de Aparatos"
         Top             =   2460
         Width           =   1395
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   51
         Left            =   4380
         TabIndex        =   201
         Top             =   1740
         Width           =   1575
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   52
         Left            =   1740
         TabIndex        =   200
         Top             =   1020
         Width           =   4215
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   89
         Left            =   1740
         TabIndex        =   199
         Top             =   1380
         Width           =   4215
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   90
         Left            =   1740
         TabIndex        =   198
         Top             =   1740
         Width           =   2055
      End
      Begin VB.TextBox Campo 
         Height          =   2955
         Index           =   91
         Left            =   1740
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   197
         Top             =   2100
         Width           =   4215
      End
      Begin VB.ComboBox TipoAparatos 
         Height          =   315
         Left            =   1740
         TabIndex        =   196
         Top             =   660
         Width           =   4215
      End
      Begin VB.Label Label39 
         Caption         =   "Año:"
         Height          =   195
         Left            =   3960
         TabIndex        =   208
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label Label86 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "A P A R A T O S    E L E C T R O N I C O S"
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
         Left            =   120
         TabIndex        =   207
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label85 
         Caption         =   "Marca:"
         Height          =   195
         Left            =   120
         TabIndex        =   206
         Top             =   1080
         Width           =   1275
      End
      Begin VB.Label Label84 
         Caption         =   "Modelo:"
         Height          =   195
         Left            =   120
         TabIndex        =   205
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label83 
         Caption         =   "No. Serie:"
         Height          =   195
         Left            =   120
         TabIndex        =   204
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label82 
         Caption         =   "Caracteristicas:"
         Height          =   195
         Left            =   120
         TabIndex        =   203
         Top             =   2160
         Width           =   1635
      End
      Begin VB.Label Label46 
         Caption         =   "Clasificación Aparato:"
         Height          =   195
         Left            =   120
         TabIndex        =   202
         Top             =   720
         Width           =   2355
      End
   End
   Begin VB.Frame FRelojes 
      Height          =   855
      Left            =   5100
      TabIndex        =   113
      Top             =   9960
      Visible         =   0   'False
      Width           =   735
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   36
         Left            =   1140
         TabIndex        =   38
         Top             =   660
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   37
         Left            =   1140
         TabIndex        =   39
         Top             =   1020
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   38
         Left            =   1140
         TabIndex        =   40
         Top             =   1380
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   39
         Left            =   1140
         TabIndex        =   41
         Top             =   1740
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   40
         Left            =   1140
         TabIndex        =   42
         Top             =   2100
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Height          =   2655
         Index           =   41
         Left            =   1140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   44
         Top             =   2460
         Width           =   4815
      End
      Begin VB.Label Label71 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "R E L O J E S   F I N O S"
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
         Left            =   120
         TabIndex        =   120
         Top             =   240
         Width           =   5775
      End
      Begin VB.Label Label70 
         Caption         =   "Oro:"
         Height          =   195
         Left            =   120
         TabIndex        =   119
         Top             =   720
         Width           =   1035
      End
      Begin VB.Label Label69 
         Caption         =   "Acero Oro:"
         Height          =   195
         Left            =   120
         TabIndex        =   118
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label68 
         Caption         =   "Acero:"
         Height          =   195
         Left            =   120
         TabIndex        =   117
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label67 
         Caption         =   "Piel:"
         Height          =   195
         Left            =   120
         TabIndex        =   116
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label Label65 
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   120
         TabIndex        =   115
         Top             =   2520
         Width           =   1395
      End
      Begin VB.Label Label55 
         Caption         =   "Otros:"
         Height          =   195
         Left            =   120
         TabIndex        =   114
         Top             =   2160
         Width           =   1095
      End
   End
   Begin VB.Frame FVarios 
      Height          =   1035
      Left            =   1020
      TabIndex        =   130
      Top             =   9900
      Visible         =   0   'False
      Width           =   795
      Begin VB.TextBox Campo 
         Height          =   2295
         Index           =   53
         Left            =   1140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   52
         Top             =   660
         Width           =   4815
      End
      Begin VB.Label Label92 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "V A R I O S"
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
         Left            =   120
         TabIndex        =   132
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label91 
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   180
         TabIndex        =   131
         Top             =   720
         Width           =   1395
      End
   End
   Begin VB.Frame FAutos 
      Height          =   1035
      Left            =   180
      TabIndex        =   121
      Top             =   9900
      Visible         =   0   'False
      Width           =   735
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   42
         Left            =   1140
         TabIndex        =   45
         Top             =   660
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   43
         Left            =   1140
         TabIndex        =   46
         Top             =   1020
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   44
         Left            =   1140
         TabIndex        =   47
         Top             =   1380
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   45
         Left            =   1140
         TabIndex        =   48
         Top             =   1740
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   46
         Left            =   1140
         TabIndex        =   49
         Top             =   2100
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   47
         Left            =   1140
         TabIndex        =   50
         Top             =   2460
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   2235
         Index           =   48
         Left            =   1140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   51
         Top             =   2820
         Width           =   4815
      End
      Begin VB.Label Label78 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "A U T O S  /  M O T O S"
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
         Left            =   120
         TabIndex        =   129
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label77 
         Caption         =   "Marca:"
         Height          =   195
         Left            =   120
         TabIndex        =   128
         Top             =   720
         Width           =   1035
      End
      Begin VB.Label Label76 
         Caption         =   "Tipo:"
         Height          =   195
         Left            =   120
         TabIndex        =   127
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label75 
         Caption         =   "Modelo:"
         Height          =   195
         Left            =   120
         TabIndex        =   126
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label74 
         Caption         =   "Placas:"
         Height          =   195
         Left            =   120
         TabIndex        =   125
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label Label73 
         Caption         =   "Observación:"
         Height          =   195
         Left            =   120
         TabIndex        =   124
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Label Label72 
         Caption         =   "Color:"
         Height          =   195
         Left            =   120
         TabIndex        =   123
         Top             =   2520
         Width           =   1215
      End
      Begin VB.Label Label64 
         Caption         =   "No. Serie:"
         Height          =   195
         Left            =   120
         TabIndex        =   122
         Top             =   2160
         Width           =   1095
      End
   End
   Begin VB.Frame FPeriodo 
      Height          =   2355
      Left            =   8100
      TabIndex        =   60
      Top             =   900
      Width           =   4575
      Begin VB.ComboBox Promocion 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1080
         TabIndex        =   139
         Top             =   1860
         Width           =   3375
      End
      Begin VB.ComboBox Vencimiento 
         Height          =   315
         Index           =   0
         Left            =   1080
         TabIndex        =   24
         Top             =   1020
         Width           =   1215
      End
      Begin VB.Image Image1 
         Height          =   660
         Left            =   660
         Picture         =   "SisCasaEmpeño0201.frx":0BD4
         Top             =   240
         Width           =   3390
      End
      Begin VB.Label Label9 
         Caption         =   "Promoción:"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   140
         Top             =   1920
         Width           =   1875
      End
      Begin VB.Label UltimoFolio 
         Alignment       =   2  'Center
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
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   3600
         TabIndex        =   138
         Top             =   1500
         Width           =   915
      End
      Begin VB.Label Label42 
         Alignment       =   1  'Right Justify
         Caption         =   " Último Folio Asignado"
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
         Left            =   3540
         TabIndex        =   137
         Top             =   1080
         Width           =   915
      End
      Begin VB.Label VDias 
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
         Height          =   255
         Left            =   2340
         TabIndex        =   133
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label TFechaVencimiento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   1080
         TabIndex        =   80
         Top             =   1380
         Width           =   2475
      End
      Begin VB.Label Label9 
         Caption         =   "Vencimiento:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   75
         Top             =   1500
         Width           =   2475
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   74
         Top             =   1080
         Width           =   1755
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   795
      Left            =   60
      TabIndex        =   58
      Top             =   900
      Width           =   7995
      Begin VB.Label Verificando 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Verificando Cliente en el Catálogo Espere un momento !!!!!"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   4860
         TabIndex        =   193
         Top             =   180
         Visible         =   0   'False
         Width           =   3015
      End
      Begin VB.Label Cliente 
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
         Left            =   3960
         TabIndex        =   85
         Top             =   240
         Width           =   795
      End
      Begin VB.Label Label6 
         Caption         =   "No. Cliente:"
         Height          =   195
         Left            =   3060
         TabIndex        =   84
         Top             =   300
         Width           =   855
      End
      Begin VB.Label FechaBoleta 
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
         Left            =   1740
         TabIndex        =   79
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de la Boleta:"
         Height          =   195
         Left            =   180
         TabIndex        =   59
         Top             =   300
         Width           =   1755
      End
   End
   Begin VB.Frame FCliente 
      Height          =   1515
      Left            =   60
      TabIndex        =   53
      Top             =   1740
      Width           =   7995
      Begin VB.CommandButton EditarCliente 
         Height          =   315
         Left            =   7080
         Picture         =   "SisCasaEmpeño0201.frx":132C
         Style           =   1  'Graphical
         TabIndex        =   213
         TabStop         =   0   'False
         ToolTipText     =   "Editar Cliente"
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton DespliegaCredencial 
         Height          =   315
         Left            =   7500
         Picture         =   "SisCasaEmpeño0201.frx":1636
         Style           =   1  'Graphical
         TabIndex        =   210
         TabStop         =   0   'False
         ToolTipText     =   "Ver Credencial de Elector"
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton VerificaBoletinado 
         Height          =   315
         Left            =   7500
         Picture         =   "SisCasaEmpeño0201.frx":1940
         Style           =   1  'Graphical
         TabIndex        =   142
         TabStop         =   0   'False
         ToolTipText     =   "Verifica si el Cliente está Boletinado"
         Top             =   300
         Width           =   375
      End
      Begin VB.ComboBox Categoria 
         Height          =   315
         Left            =   4680
         TabIndex        =   2
         Top             =   1020
         Width           =   3195
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   1
         Top             =   1020
         Width           =   2055
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   0
         Top             =   300
         Width           =   5955
      End
      Begin VB.Label Identificacion 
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
         Left            =   1500
         TabIndex        =   102
         Top             =   660
         Width           =   5475
      End
      Begin VB.Label Label8 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   3780
         TabIndex        =   57
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "Número de Bolsa:"
         Height          =   195
         Left            =   180
         TabIndex        =   56
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label4 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   180
         TabIndex        =   55
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "Cliente:"
         Height          =   195
         Left            =   180
         TabIndex        =   54
         Top             =   360
         Width           =   1455
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   78
      Top             =   0
      Width           =   12705
      _ExtentX        =   22410
      _ExtentY        =   1535
      ButtonWidth     =   3254
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Guardar Boleta"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F8 Historial Cliente"
            Object.ToolTipText     =   "Consulta del Historial del Cliente"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   16
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   11580
      Top             =   10320
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   16
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":1C4A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":2524
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":283E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":2B58
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":2E72
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":318C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":34A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":37C0
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":3ADA
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":43B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":46CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":4FA8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":52C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":5B9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":5FEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0201.frx":68C8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame FPrestamo 
      Height          =   6435
      Left            =   6180
      TabIndex        =   69
      Top             =   3300
      Width           =   6495
      Begin TabDlg.SSTab Folder 
         Height          =   3915
         Left            =   120
         TabIndex        =   134
         TabStop         =   0   'False
         Top             =   2400
         Width           =   6315
         _ExtentX        =   11139
         _ExtentY        =   6906
         _Version        =   393216
         Style           =   1
         TabHeight       =   520
         TabCaption(0)   =   "Tradicional"
         TabPicture(0)   =   "SisCasaEmpeño0201.frx":6BE2
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Historial(0)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Pagos"
         TabPicture(1)   =   "SisCasaEmpeño0201.frx":6BFE
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Historial(1)"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Bonificaciones"
         TabPicture(2)   =   "SisCasaEmpeño0201.frx":6C1A
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Historial(2)"
         Tab(2).ControlCount=   1
         Begin VB.Label Historial 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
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
            Height          =   3495
            Index           =   2
            Left            =   -74940
            TabIndex        =   141
            Top             =   360
            Width           =   6195
         End
         Begin VB.Label Historial 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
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
            Height          =   3495
            Index           =   1
            Left            =   -74940
            TabIndex        =   136
            Top             =   360
            Width           =   6195
         End
         Begin VB.Label Historial 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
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
            Height          =   3495
            Index           =   0
            Left            =   60
            TabIndex        =   135
            Top             =   360
            Width           =   6195
            WordWrap        =   -1  'True
         End
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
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
         Left            =   4620
         TabIndex        =   25
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label TipoCliente 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   72
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   1575
         Left            =   540
         TabIndex        =   211
         Top             =   420
         Width           =   2475
      End
      Begin VB.Shape Shape9 
         BorderWidth     =   2
         Height          =   2115
         Left            =   180
         Shape           =   4  'Rounded Rectangle
         Top             =   180
         Width           =   6195
      End
      Begin VB.Label Comisiones 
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
         Left            =   4620
         TabIndex        =   83
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label ValorComercial 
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
         Left            =   4620
         TabIndex        =   82
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Comision 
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
         Left            =   4620
         TabIndex        =   81
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Total 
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
         Left            =   4620
         TabIndex        =   77
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label Label10 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Left            =   3360
         TabIndex        =   76
         Top             =   1860
         Width           =   1755
      End
      Begin VB.Label Label22 
         Caption         =   "Comisiones:"
         Height          =   195
         Left            =   3360
         TabIndex        =   73
         Top             =   1500
         Width           =   1815
      End
      Begin VB.Label Label20 
         Caption         =   "% de Comisión:"
         Height          =   195
         Left            =   3360
         TabIndex        =   72
         Top             =   1140
         Width           =   1815
      End
      Begin VB.Label Label19 
         Caption         =   "Valor Comercial:"
         Height          =   195
         Left            =   3360
         TabIndex        =   71
         Top             =   780
         Width           =   1875
      End
      Begin VB.Label Label18 
         Caption         =   "Valor Préstamo:"
         Height          =   195
         Left            =   3360
         TabIndex        =   70
         Top             =   420
         Width           =   2475
      End
   End
   Begin VB.Frame FPlata 
      Height          =   1035
      Left            =   4020
      TabIndex        =   158
      Top             =   10020
      Visible         =   0   'False
      Width           =   795
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   82
         Left            =   2520
         TabIndex        =   191
         Top             =   2760
         Width           =   555
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   81
         Left            =   2520
         TabIndex        =   190
         Top             =   2400
         Width           =   555
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   80
         Left            =   2520
         TabIndex        =   189
         Top             =   2040
         Width           =   555
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   79
         Left            =   2520
         TabIndex        =   188
         Top             =   1680
         Width           =   555
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   78
         Left            =   2520
         TabIndex        =   187
         Top             =   1320
         Width           =   555
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   66
         Left            =   840
         TabIndex        =   176
         Top             =   1320
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   67
         Left            =   840
         TabIndex        =   175
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   68
         Left            =   840
         TabIndex        =   174
         Top             =   2040
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   69
         Left            =   840
         TabIndex        =   173
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   70
         Left            =   840
         TabIndex        =   172
         Top             =   2760
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   71
         Left            =   840
         TabIndex        =   171
         Top             =   3120
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   83
         Left            =   3120
         ScrollBars      =   2  'Vertical
         TabIndex        =   170
         Top             =   1320
         Width           =   2835
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   84
         Left            =   3120
         ScrollBars      =   2  'Vertical
         TabIndex        =   169
         Top             =   1680
         Width           =   2835
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   85
         Left            =   3120
         ScrollBars      =   2  'Vertical
         TabIndex        =   168
         Top             =   2040
         Width           =   2835
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   86
         Left            =   3120
         ScrollBars      =   2  'Vertical
         TabIndex        =   167
         Top             =   2400
         Width           =   2835
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   87
         Left            =   3120
         ScrollBars      =   2  'Vertical
         TabIndex        =   166
         Top             =   2760
         Width           =   2835
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   88
         Left            =   3120
         ScrollBars      =   2  'Vertical
         TabIndex        =   165
         Top             =   3120
         Width           =   2835
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   72
         Left            =   1620
         TabIndex        =   164
         Top             =   1320
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   73
         Left            =   1620
         TabIndex        =   163
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   74
         Left            =   1620
         TabIndex        =   162
         Top             =   2040
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   75
         Left            =   1620
         TabIndex        =   161
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   76
         Left            =   1620
         TabIndex        =   160
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   77
         Left            =   1620
         TabIndex        =   159
         Top             =   3120
         Width           =   855
      End
      Begin VB.Label DescripcionPlata 
         Alignment       =   2  'Center
         Caption         =   "D e s c r i p c i ó n"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   194
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label Label13 
         Caption         =   "Cant Mon"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2520
         TabIndex        =   192
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "P L A T A"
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
         Left            =   120
         TabIndex        =   186
         Top             =   600
         Width           =   5835
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 500:"
         Height          =   195
         Index           =   25
         Left            =   120
         TabIndex        =   185
         Top             =   1380
         Width           =   1035
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 720:"
         Height          =   195
         Index           =   24
         Left            =   120
         TabIndex        =   184
         Top             =   1740
         Width           =   1215
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 900:"
         Height          =   195
         Index           =   23
         Left            =   120
         TabIndex        =   183
         Top             =   2100
         Width           =   1215
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 925:"
         Height          =   195
         Index           =   22
         Left            =   120
         TabIndex        =   182
         Top             =   2460
         Width           =   1095
      End
      Begin VB.Label Ley 
         Caption         =   "Joyería:"
         Height          =   195
         Index           =   20
         Left            =   120
         TabIndex        =   181
         Top             =   3180
         Width           =   1035
      End
      Begin VB.Label Label28 
         Alignment       =   2  'Center
         Caption         =   "D e s c r i p c i o n e s"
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
         Height          =   195
         Left            =   3180
         TabIndex        =   180
         Top             =   1080
         Width           =   2775
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 999:"
         Height          =   195
         Index           =   19
         Left            =   120
         TabIndex        =   179
         Top             =   2820
         Width           =   1095
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         Caption         =   "Gramos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   840
         TabIndex        =   178
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         Caption         =   "Costo x Gr"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1620
         TabIndex        =   177
         Top             =   1080
         Width           =   855
      End
   End
   Begin VB.Frame FOro 
      Height          =   6435
      Left            =   60
      TabIndex        =   61
      Top             =   3300
      Visible         =   0   'False
      Width           =   6075
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   65
         Left            =   4920
         TabIndex        =   155
         Top             =   5160
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   64
         Left            =   3960
         TabIndex        =   154
         Top             =   5160
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   63
         Left            =   3000
         TabIndex        =   153
         Top             =   5160
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   62
         Left            =   2040
         TabIndex        =   152
         Top             =   5160
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   61
         Left            =   1080
         TabIndex        =   151
         Top             =   5160
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   60
         Left            =   120
         TabIndex        =   150
         Top             =   5160
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   59
         Left            =   1620
         TabIndex        =   149
         Top             =   3480
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   58
         Left            =   1620
         TabIndex        =   148
         Top             =   3120
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   56
         Left            =   1620
         TabIndex        =   147
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   55
         Left            =   1620
         TabIndex        =   146
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   54
         Left            =   1620
         TabIndex        =   145
         Top             =   2040
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   50
         Left            =   1620
         TabIndex        =   144
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   49
         Left            =   1620
         TabIndex        =   143
         Top             =   1320
         Width           =   855
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   22
         Left            =   2520
         ScrollBars      =   2  'Vertical
         TabIndex        =   17
         Top             =   3480
         Width           =   3435
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   21
         Left            =   2520
         ScrollBars      =   2  'Vertical
         TabIndex        =   15
         Top             =   3120
         Width           =   3435
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   20
         Left            =   2520
         ScrollBars      =   2  'Vertical
         TabIndex        =   13
         Top             =   2760
         Width           =   3435
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   19
         Left            =   2520
         ScrollBars      =   2  'Vertical
         TabIndex        =   11
         Top             =   2400
         Width           =   3435
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   18
         Left            =   2520
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Top             =   2040
         Width           =   3435
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   17
         Left            =   2520
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   1680
         Width           =   3435
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   14
         Left            =   4920
         TabIndex        =   23
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   13
         Left            =   3960
         TabIndex        =   22
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   12
         Left            =   3000
         TabIndex        =   21
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   11
         Left            =   2040
         TabIndex        =   20
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   10
         Left            =   1080
         TabIndex        =   19
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   9
         Left            =   120
         TabIndex        =   18
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   8
         Left            =   840
         TabIndex        =   16
         Top             =   3480
         Width           =   735
      End
      Begin VB.ComboBox Cotizacion 
         Height          =   315
         Left            =   1620
         TabIndex        =   3
         Top             =   240
         Width           =   2775
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   15
         Left            =   2520
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   1320
         Width           =   3435
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   7
         Left            =   840
         TabIndex        =   14
         Top             =   3120
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   6
         Left            =   840
         TabIndex        =   12
         Top             =   2760
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   5
         Left            =   840
         TabIndex        =   10
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   4
         Left            =   840
         TabIndex        =   8
         Top             =   2040
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   3
         Left            =   840
         TabIndex        =   6
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   2
         Left            =   840
         TabIndex        =   4
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Descripcion 
         Alignment       =   2  'Center
         Caption         =   "Descripción"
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
         Height          =   195
         Left            =   4560
         TabIndex        =   209
         Top             =   300
         Width           =   1275
      End
      Begin VB.Label Label44 
         Alignment       =   2  'Center
         Caption         =   "Costo x Gr"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1620
         TabIndex        =   157
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label41 
         Alignment       =   2  'Center
         Caption         =   "Gramos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   840
         TabIndex        =   156
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Label38 
         Alignment       =   2  'Center
         Caption         =   "41.6 grs"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4920
         TabIndex        =   101
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label37 
         Alignment       =   2  'Center
         Caption         =   "8.3 grs"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3000
         TabIndex        =   100
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label36 
         Alignment       =   2  'Center
         Caption         =   "4.1 grs"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2040
         TabIndex        =   99
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label35 
         Alignment       =   2  'Center
         Caption         =   "2.1 grs"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1080
         TabIndex        =   98
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label34 
         Alignment       =   2  'Center
         Caption         =   "1.7 grs"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   120
         TabIndex        =   97
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         Caption         =   "16.6 grs"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3960
         TabIndex        =   96
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label25 
         Caption         =   "Cotización de Oro:"
         Height          =   195
         Left            =   180
         TabIndex        =   94
         Top             =   300
         Width           =   2355
      End
      Begin VB.Label Label31 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "M O N E D A S    D E    O R O"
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
         Left            =   120
         TabIndex        =   93
         Top             =   3900
         Width           =   5775
      End
      Begin VB.Label Kilataje 
         Alignment       =   2  'Center
         Caption         =   "20 Pesos"
         Height          =   195
         Index           =   11
         Left            =   3960
         TabIndex        =   92
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Kilataje 
         Alignment       =   2  'Center
         Caption         =   "2 Pesos"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   91
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Kilataje 
         Alignment       =   2  'Center
         Caption         =   "2½ Pesos"
         Height          =   195
         Index           =   8
         Left            =   1080
         TabIndex        =   90
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Kilataje 
         Alignment       =   2  'Center
         Caption         =   "5 Pesos"
         Height          =   195
         Index           =   9
         Left            =   2040
         TabIndex        =   89
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Kilataje 
         Alignment       =   2  'Center
         Caption         =   "10 Pesos"
         Height          =   195
         Index           =   10
         Left            =   3000
         TabIndex        =   88
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Kilataje 
         Alignment       =   2  'Center
         Caption         =   "50 Pesos"
         Height          =   195
         Index           =   12
         Left            =   4920
         TabIndex        =   87
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Kilataje 
         Caption         =   "21 K:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   86
         Top             =   2820
         Width           =   1095
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         Caption         =   "D e s c r i p c i o n e s"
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
         Height          =   195
         Left            =   2580
         TabIndex        =   68
         Top             =   1080
         Width           =   3375
      End
      Begin VB.Label Kilataje 
         Caption         =   "Oro Fino:"
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   67
         Top             =   3180
         Width           =   1035
      End
      Begin VB.Label Kilataje 
         Caption         =   "Medalla:"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   66
         Top             =   3540
         Width           =   1155
      End
      Begin VB.Label Kilataje 
         Caption         =   "18 K:"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   65
         Top             =   2460
         Width           =   1095
      End
      Begin VB.Label Kilataje 
         Caption         =   "14 K:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   64
         Top             =   2100
         Width           =   1215
      End
      Begin VB.Label Kilataje 
         Caption         =   "10 K:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   63
         Top             =   1740
         Width           =   1215
      End
      Begin VB.Label Kilataje 
         Caption         =   "8 K:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   62
         Top             =   1380
         Width           =   1035
      End
      Begin VB.Label Label32 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "O R O"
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
         TabIndex        =   95
         Top             =   660
         Width           =   5775
      End
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "1. Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "2. Limpiar Datos"
         Index           =   2
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "3. Historial del Cliente"
         Index           =   3
         Shortcut        =   {F8}
      End
      Begin VB.Menu Opciones 
         Caption         =   "4. Salir"
         Index           =   4
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBCapturaPrestamosTradicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaPrestamoTradicional
'   ARCHIVO     : SisCasaEmpeño0201.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE PRESTAMOS TRADICIONAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 30-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VComision As Double
Dim VComisionOriginal As Double
Dim VComisiones As Double
Dim VAvaluo As Double
Dim VFestivo As String
Dim VPrestamo As Double
Dim VTotal As Double
Dim VClasificacion As Integer
Dim FolioSiguiente As Long
Dim VCotizacion As Double
Dim VOro(15, 4) As Double
Dim VPlata(15) As Double
Dim VTC As Integer
Dim VFechaVencimiento As Date
Dim VCliente As String
Dim VDiasCambio As Integer
Dim VDiasRegalo As Integer
Dim SWStopCotiza As Boolean
Dim SWStopCliente As Boolean
Dim VPrestamoAnterior As Double
Dim VCargaBoleta As Boolean
Dim VSugeridoANT As Double
Dim VCB As String
Dim NoUsuarioCAJA As Integer
Dim VDescripcion As String
Dim VLineas As Integer
Dim IAcc As Integer
Dim In2 As Integer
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
Dim CPlazo As Double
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
Dim VAceptarPagoFacil As String
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 16 Then
       '----- Inicializo Valores de Préstamo
       Campo(16).Text = Format(Campo(16).Text, "########0.00")
       ValorComercial.Caption = "$0.00"
       Total.Caption = "$0.00"
       Comisiones.Caption = "$0.00"
       Comision.Caption = "0.00"
    End If
    If Index >= 2 And Index <= 8 Then
       '----- Inicializo Valores de Gramos ORO
       Campo(Index).Text = Format(Campo(Index).Text, "####0.00")
    End If
    If Index = 49 Or Index = 50 Or Index = 54 Or Index = 55 Or Index = 56 Or Index = 58 Or Index = 59 Or Index = 60 Or Index = 61 Or Index = 62 Or Index = 63 Or Index = 64 Or Index = 65 Then
       '----- Inicializo Valores de Costos de ORO
       Campo(Index).Text = Format(Campo(Index).Text, "####0.00")
    End If
    If Index >= 9 And Index <= 14 Then
       '----- Inicializo Valores de Monedas ORO
       Campo(Index).Text = Format(Campo(Index).Text, "####0")
    End If
    If Index = 23 Or Index = 25 Or Index = 27 Or Index = 29 Or Index = 31 Or Index = 33 Then
       '----- Inicializo Valores de Gramos de BRILLANTES
       Campo(Index).Text = Format(Campo(Index).Text, "####0.00")
    End If
    If Index >= 36 And Index <= 40 Then
       '----- Inicializo Valores de Gramos de RELOJES FINOS
       Campo(Index).Text = Format(Campo(Index).Text, "####0.00")
    End If
    If Index >= 66 And Index <= 77 Then
       '----- Inicializo Valores de Gramos PLATA
       Campo(Index).Text = Format(Campo(Index).Text, "####0.00")
    End If
    If Index >= 78 And Index <= 82 Then
       '----- Inicializo Valores Monedas de PLATA
       Campo(Index).Text = Format(Campo(Index).Text, "###0")
    End If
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
          '----- Valido Cliente Boletinado
          VCB = EsClienteBoletinado(Campo(0).Text)
          If Left(VCB, 1) = "S" Then
             Mensaje ("CLIENTE BOLETINADO" & Salto & Trim(Mid(VCB, 2, 120)))
          End If
          '----- Valido Cliente en Catálogo
          If Len(Trim(Campo(0).Text)) <> 0 Then
             If SWStopCliente = True Then
                '----- Verifico Cliente
                VerificaCliente Campo(0).Text
                '----- Obtegno Tipo de Cliente
                TipoCliente.Caption = DameClasificacionClienteCORTO(DameNumeroClasificacionCliente(Val(Cliente.Caption)))
                '----- Obtengo Historia del Sistema Tradicional
                Historial(0).Caption = DameHistorialClienteTRADICIONAL(Val(Cliente.Caption))
                Historial(1).Caption = ""
                Historial(2).Caption = ""
                DoEvents
             Else
                SWStopCliente = True
             End If
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 8 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 9 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 10 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 12 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 13 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 14 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 15 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 16 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 17 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 18 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 19 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 20 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 21 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 22 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 23 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 24 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 25 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 26 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 27 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 28 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 29 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 30 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 31 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 32 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 33 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 34 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 35 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 36 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 37 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 38 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 39 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 40 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 41 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 42 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 43 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 44 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 45 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 46 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 47 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 48 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 51 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 52 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 53 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 49 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 50 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 54 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 55 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 56 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 58 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 59 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 60 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 61 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 62 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 63 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 64 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 65 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 66 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 67 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 68 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 69 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 70 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 71 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 72 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 73 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 74 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 75 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 76 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 77 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 78 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 79 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 80 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 81 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 82 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 83 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 84 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 85 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 86 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 87 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 88 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 89 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 90 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 91 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index = 0 Then
       '----- Valido Cliente en Catálogo
       If Len(Trim(Campo(0).Text)) <> 0 Then
          '----- Obtengo Historia del Sistema Tradicional Nuevo
          Historial(0).Caption = DameHistorialClienteTRADICIONAL(Val(Cliente.Caption))
          Historial(1).Caption = ""
          Historial(2).Caption = ""
       End If
    End If
    If (Index >= 2 And Index <= 8) Or (Index >= 9 And Index <= 14) Or (Index >= 58 And Index <= 65) Or Index = 49 Or Index = 50 Or Index = 54 Or Index = 55 Or Index = 56 Then
       '----- Cotizo Préstamo ORO
       If SWStopCotiza = True Then
          VCotizacion = Redondea(CalculaPrestamoOro())
          Campo(16).Text = Format(VCotizacion, "$###,###,##0.00")
       End If
       '----- Calculo Pagos
       CalculaPagos
    End If
    If (Index >= 66 And Index <= 77) Then
       '----- Cotizo Préstamo PLATA
       If SWStopCotiza = True Then
          VCotizacion = Redondea(CalculaPrestamoPlata())
          Campo(16).Text = Format(VCotizacion, "$###,###,##0.00")
       End If
       '----- Calculo Pagos
       CalculaPagos
    End If
    If Index = 16 Then
       '----- Formateo Valor de Préstamo
       Campo(16).Text = Format(Campo(16).Text, "$###,###,##0.00")
       '----- Obtengo Datos de Promociones
       PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
       InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
       CambioComisionPASO = DameCambioInteresPromocion(Trim(Promocion.Text))
       '----- Defino Comisión según Días de Vencimiento
       DeterminaComision
       '----- Despliego Comisión
       Comision.Caption = Format(VComision, "##0.00")
       '----- Calculo Pagos
       If Val(StripString(Campo(16).Text)) <> 0 Then
          '----- Calculo Pagos
          CalculaPagos
       End If
    End If
    If Index >= 2 And Index <= 8 Then
       '----- Formateo Gramos de ORO
       Campo(Index).Text = Format(Campo(Index).Text, "###0.00")
    End If
    If Index = 49 Or Index = 50 Or Index = 54 Or Index = 55 Or Index = 56 Or Index = 58 Or Index = 59 Or Index = 60 Or Index = 61 Or Index = 62 Or Index = 63 Or Index = 64 Or Index = 65 Then
       '----- Formateo Costos de ORO
       Campo(Index).Text = Format(Campo(Index).Text, "##,##0.00")
    End If
    If Index >= 9 And Index <= 14 Then
       '----- Formateo Monedas ORO
       Campo(Index).Text = Format(Campo(Index).Text, "####0")
    End If
    If Index = 23 Or Index = 25 Or Index = 27 Or Index = 29 Or Index = 31 Or Index = 33 Then
       '----- Formateo Gramos de BRILLANTES
       Campo(Index).Text = Format(Campo(Index).Text, "###0.00")
    End If
    If Index >= 36 And Index <= 40 Then
       '----- Formateo Gramos de RELOJES FINOS
       Campo(Index).Text = Format(Campo(Index).Text, "###0.00")
    End If
    If Index >= 66 And Index <= 71 Then
       '----- Formateo Gramos de PALTA
       Campo(Index).Text = Format(Campo(Index).Text, "###0.00")
    End If
    If Index >= 72 And Index <= 77 Then
       '----- Formateo Costos de PALTA
       Campo(Index).Text = Format(Campo(Index).Text, "##,##0.00")
    End If
    If Index >= 78 And Index <= 82 Then
       '----- Formateo Monedas PALTA
       Campo(Index).Text = Format(Campo(Index).Text, "###0")
    End If
End Sub
Private Sub Categoria_Click()
    '----- Habilito Categorias
    HabilitaCategoria
    '----- Obtengo Datos de Promociones
    PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
    InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
    CambioComisionPASO = DameCambioInteresPromocion(Trim(Promocion.Text))
    '----- Defino Comisión según Días de Vencimiento
    DeterminaComision
    '----- Despliego Comision
    Comision.Caption = Format(VComision, "##0.00")
    '----- Calculo de Préstamo ORO
    If Val(Left(Categoria.Text, 2)) = 1 Then
       VCotizacion = Redondea(CalculaPrestamoOro())
       Campo(16).Text = Format(VCotizacion, "$###,###,##0.00")
    Else
       '----- Calculo de Préstamo PLATA
       If Val(Left(Categoria.Text, 2)) = 7 Then
          VCotizacion = Redondea(CalculaPrestamoPlata())
          Campo(16).Text = Format(VCotizacion, "$###,###,##0.00")
       Else
          Campo(16).Text = "0.00"
       End If
    End If
    '----- Calculo Pagos
    CalculaPagos
    '----- Redefine Vencimiento
    If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 5 Or Val(Left(Categoria.Text, 2)) = 7 Then
       Vencimiento(0).Clear
       Vencimiento(0).AddItem "30 DIAS"
       Vencimiento(0).AddItem "15 DIAS"
       Vencimiento(0).AddItem "07 DIAS"
       Vencimiento(0).AddItem "01 DIA"
       Vencimiento(0).ListIndex = 0
    Else
       Vencimiento(0).Clear
       Vencimiento(0).AddItem "30 DIAS"
       Vencimiento(0).AddItem "15 DIAS"
       Vencimiento(0).AddItem "07 DIAS"
       Vencimiento(0).ListIndex = 0
    End If
    '----- Despliega Cotización de ORO o PLATA
    If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 7 Then
       If Val(Left(Categoria.Text, 2)) = 1 Then
          DespliegaCotizacionORO
       Else
          DespliegaCotizacionPLATA
       End If
       Campo(16).Enabled = False
    Else
       Campo(16).Enabled = True
    End If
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
Private Sub Comision_DblClick()
    '----- Pido Autorización del Cambio de Comisiones
    If Val(StripString(Campo(16).Text)) <> 0 Then
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cambio"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para cambiar la Comisión de la Boleta"
          Exit Sub
       End If
       NoUsuarioComisionGLOBAL = NoUsuarioAutorizoGLOBAL
       '----- Capturo Nuevo Interes
       CantidadPASO = VComision
       MotivoPASO = "*"
       MotivoInteresPASO = "*"
       DoEvents
       MBCapturaInteres.Show 1
       DoEvents
       If CantidadPASO <> 0 Then
          VComision = CantidadPASO
          MotivoInteresPASO = MotivoPASO
          Comision.Caption = Format(VComision, "##0.00")
          '----- Recalculo Valores
          CalculaPagos
       End If
       Vencimiento(0).SetFocus
    End If
End Sub
Private Sub ConsultaCatalogoAparatos_Click()
    '----- Despliega Catálogo de Aparatos
    FiltroPASO = DameNumeroTipoAparato(TipoAparatos.Text)
    MarcaPASO = ""
    ModeloPASO = ""
    PrecioPASO = 0
    SqlCargaNUME = ""
    MBMuestraCatalogoAparatos.Show 1
    DoEvents
    If Vacio(MarcaPASO) = "N" Then
       Campo(52).Text = MarcaPASO
    End If
    If Vacio(ModeloPASO) = "N" Then
       Campo(89).Text = ModeloPASO
    End If
    If PrecioPASO <> 0 Then
       Campo(16).Text = Format(PrecioPASO, "$###,##0.00")
    End If
    If Vacio(MarcaPASO) = "N" Then
       Campo(90).SetFocus
    Else
       Campo(52).Text = ""
       Campo(89).Text = ""
       Campo(16).Text = "$0.00"
       TipoAparatos.SetFocus
    End If
End Sub
Private Sub Cotizacion_Click()
    '----- Despliega Cotización de ORO o PLATA
    If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 7 Then
       If Val(Left(Categoria.Text, 2)) = 1 Then
          DespliegaCotizacionORO
       Else
          DespliegaCotizacionPLATA
       End If
       Campo(16).Enabled = False
    Else
       Campo(16).Enabled = True
    End If
    DoEvents
    '----- Cotizo Préstamo ORO
    If SWStopCotiza = True Then
       VCotizacion = Redondea(CalculaPrestamoOro())
       Campo(16).Text = Format(VCotizacion, "$###,###,##0.00")
       '----- Calculo Pagos
       CalculaPagos
    End If
End Sub
Private Sub Cotizacion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Cotizacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Descripcion_Click()
    '----- Captura de Descripción Adicional de Joyería ORO
    If Val(Left(Categoria.Text, 2)) = 1 Then
       MBCapturaDescripcionAdicional.Show 1
       DoEvents
       Vencimiento(0).SetFocus
    End If
End Sub
Private Sub DescripcionPlata_Click()
    '----- Captura de Descripción Adicional de Joyería PLATA
    If Val(Left(Categoria.Text, 2)) = 7 Then
       MBCapturaDescripcionAdicional.Show 1
       DoEvents
       Vencimiento(0).SetFocus
    End If
End Sub
Private Sub DespliegaCredencial_Click()
    '----- Despliego Credencial de Elector
    If Vacio(Campo(0).Text) = "N" Then
       ClientePASO = Campo(0).Text
       MBMuestraCredencialCliente.LNombre.Caption = Campo(0).Text
       MBMuestraCredencialCliente.Show 1
    Else
       Campo(0).SetFocus
    End If
End Sub
Private Sub EditarCliente_Click()
    '----- Edición de Cliente
    If Val(Cliente.Caption) <> 0 Then
       NombreClienteNUEVO = ""
       NumeroClienteEDICION = Val(Cliente.Caption)
       AltaClienteNUEVO = False
       ClienteEDICION = True
       '----- Muestro Pantalla de Captura de Clientes
       MBCatalogosClientes.Show 1
       Campo(0).Text = DameNombreCliente(Val(Cliente.Caption))
       Identificacion.Caption = DameIdentificacionCliente(Val(Cliente.Caption))
       TipoCliente.Caption = DameClasificacionClienteCORTO(DameNumeroClasificacionCliente(Val(Cliente.Caption)))
       DoEvents
       Campo(1).SetFocus
    Else
       Campo(0).SetFocus
    End If
End Sub
Private Sub Folder_Click(PreviousTab As Integer)
    Select Case Folder.Tab
           Case Is = 0
                If Vacio(Historial(0).Caption) = "S" Then
                   Historial(0).Caption = DameHistorialClienteTRADICIONAL(Val(Cliente.Caption))
                End If
           Case Is = 1
                If Vacio(Historial(1).Caption) = "S" Then
                   Historial(1).Caption = DameHistorialClientePAGOS(Val(Cliente.Caption))
                End If
           Case Is = 2
                If Vacio(Historial(2).Caption) = "S" Then
                   Historial(2).Caption = DameHistorialClienteBONIFICACIONES(NoSucursalGLOBAL, Val(Cliente.Caption))
                End If
    End Select
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Promociones Capturadas
    If Vacio(Promocion.Text) = "S" Then
       Mensaje "NO puede haber Préstamos TRADICIONALES si no existe al" & Salto & _
               "menos una Promoción dada de alta en el Catálogo"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Obtengo Parámetros
    ObtengoParametros
    '----- Cargo Días de Vencimiento del Préstamo Tradicional
    Vencimiento(0).AddItem "30 DIAS"
    Vencimiento(0).AddItem "15 DIAS"
    Vencimiento(0).AddItem "07 DIAS"
    Vencimiento(0).ListIndex = 0
    '----- Cargo los Diferentes tipos de Cotización de Oro
    Cotizacion.AddItem "1: CLIENTE NUEVO"
    Cotizacion.AddItem "2: BUEN CLIENTE"
    Cotizacion.AddItem "3: EXCELENTE CLIENTE"
    Cotizacion.AddItem "4: COMPRA"
    Cotizacion.ListIndex = 0
    '----- Cargo Categorías
    CargoCategorias
    '----- Cargo Tipos de Aparatos
    CargoTiposAparatos
    '----- Cargo Cotizaciones de Oro y Monedas
    CargoCotizaciones
    '----- Cargo Promociones
    CargoPromociones
    '----- Defino TabIndex de Cada Campo
    DefinoTabIndex
    '----- Determino Fecha de la Boleta
    FechaBoleta.Caption = Format(FechaSISTEMA, "dd-mmm-yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 60
    Campo(1).MaxLength = 9
    Campo(2).MaxLength = 7
    Campo(3).MaxLength = 7
    Campo(4).MaxLength = 7
    Campo(5).MaxLength = 7
    Campo(6).MaxLength = 7
    Campo(7).MaxLength = 7
    Campo(8).MaxLength = 7
    Campo(9).MaxLength = 5
    Campo(10).MaxLength = 5
    Campo(11).MaxLength = 5
    Campo(12).MaxLength = 5
    Campo(13).MaxLength = 5
    Campo(14).MaxLength = 5
    Campo(15).MaxLength = 60
    Campo(16).MaxLength = 16
    Campo(17).MaxLength = 60
    Campo(18).MaxLength = 60
    Campo(19).MaxLength = 60
    Campo(20).MaxLength = 60
    Campo(21).MaxLength = 60
    Campo(22).MaxLength = 60
    Campo(23).MaxLength = 7
    Campo(24).MaxLength = 60
    Campo(25).MaxLength = 7
    Campo(26).MaxLength = 60
    Campo(27).MaxLength = 7
    Campo(28).MaxLength = 60
    Campo(29).MaxLength = 7
    Campo(30).MaxLength = 60
    Campo(31).MaxLength = 7
    Campo(32).MaxLength = 60
    Campo(33).MaxLength = 7
    Campo(34).MaxLength = 60
    Campo(35).MaxLength = 256
    Campo(36).MaxLength = 7
    Campo(37).MaxLength = 7
    Campo(38).MaxLength = 7
    Campo(39).MaxLength = 7
    Campo(40).MaxLength = 7
    Campo(41).MaxLength = 256
    Campo(42).MaxLength = 60
    Campo(43).MaxLength = 60
    Campo(44).MaxLength = 60
    Campo(45).MaxLength = 60
    Campo(46).MaxLength = 60
    Campo(47).MaxLength = 60
    Campo(48).MaxLength = 256
    Campo(51).MaxLength = 5
    Campo(52).MaxLength = 80
    Campo(53).MaxLength = 256
    Campo(49).MaxLength = 9
    Campo(50).MaxLength = 9
    Campo(54).MaxLength = 9
    Campo(55).MaxLength = 9
    Campo(56).MaxLength = 9
    Campo(58).MaxLength = 9
    Campo(59).MaxLength = 9
    Campo(60).MaxLength = 9
    Campo(61).MaxLength = 9
    Campo(62).MaxLength = 9
    Campo(63).MaxLength = 9
    Campo(64).MaxLength = 9
    Campo(65).MaxLength = 9
    Campo(66).MaxLength = 7
    Campo(67).MaxLength = 7
    Campo(68).MaxLength = 7
    Campo(69).MaxLength = 7
    Campo(70).MaxLength = 7
    Campo(71).MaxLength = 7
    Campo(72).MaxLength = 9
    Campo(73).MaxLength = 9
    Campo(74).MaxLength = 9
    Campo(75).MaxLength = 9
    Campo(76).MaxLength = 9
    Campo(77).MaxLength = 9
    Campo(78).MaxLength = 4
    Campo(79).MaxLength = 4
    Campo(80).MaxLength = 4
    Campo(81).MaxLength = 4
    Campo(82).MaxLength = 4
    Campo(83).MaxLength = 60
    Campo(84).MaxLength = 60
    Campo(85).MaxLength = 60
    Campo(86).MaxLength = 60
    Campo(87).MaxLength = 60
    Campo(88).MaxLength = 60
    Campo(89).MaxLength = 60
    Campo(90).MaxLength = 60
    Campo(91).MaxLength = 256
    '----- Inicializo Valores
    Limpiar
    '----- Despliega Cotización de ORO o PLATA
    If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 7 Then
       If Val(Left(Categoria.Text, 2)) = 1 Then
          DespliegaCotizacionORO
       Else
          DespliegaCotizacionPLATA
       End If
       Campo(16).Enabled = False
    Else
       Campo(16).Enabled = True
    End If
End Sub
Private Sub Kilataje_Click(Index As Integer)
    '----- Despliego Valores por Subtotal
    MBDespliegaPrestamoORO.Gramos(0).Caption = Format(Campo(2).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(1).Caption = Format(Campo(3).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(2).Caption = Format(Campo(4).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(3).Caption = Format(Campo(5).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(4).Caption = Format(Campo(6).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(5).Caption = Format(Campo(7).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(6).Caption = Format(Campo(8).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(7).Caption = Format(Campo(9).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(8).Caption = Format(Campo(10).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(9).Caption = Format(Campo(11).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(10).Caption = Format(Campo(12).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(11).Caption = Format(Campo(13).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Gramos(12).Caption = Format(Campo(14).Text, "#,##0.00")
    MBDespliegaPrestamoORO.Costo(0).Caption = Format(Campo(49).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(1).Caption = Format(Campo(50).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(2).Caption = Format(Campo(54).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(3).Caption = Format(Campo(55).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(4).Caption = Format(Campo(56).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(5).Caption = Format(Campo(58).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(6).Caption = Format(Campo(59).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(7).Caption = Format(Campo(60).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(8).Caption = Format(Campo(61).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(9).Caption = Format(Campo(62).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(10).Caption = Format(Campo(63).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(11).Caption = Format(Campo(64).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.Costo(12).Caption = Format(Campo(65).Text, "$##,##0.00")
    MBDespliegaPrestamoORO.SubTotal(0).Caption = Format(Val(Format(Campo(2).Text, "000000000.00")) * Val(Format(Campo(49).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(1).Caption = Format(Val(Format(Campo(3).Text, "000000000.00")) * Val(Format(Campo(50).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(2).Caption = Format(Val(Format(Campo(4).Text, "000000000.00")) * Val(Format(Campo(54).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(3).Caption = Format(Val(Format(Campo(5).Text, "000000000.00")) * Val(Format(Campo(55).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(4).Caption = Format(Val(Format(Campo(6).Text, "000000000.00")) * Val(Format(Campo(56).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(5).Caption = Format(Val(Format(Campo(7).Text, "000000000.00")) * Val(Format(Campo(58).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(6).Caption = Format(Val(Format(Campo(8).Text, "000000000.00")) * Val(Format(Campo(59).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(7).Caption = Format(Val(Format(Campo(9).Text, "000000000.00")) * Val(Format(Campo(60).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(8).Caption = Format(Val(Format(Campo(10).Text, "000000000.00")) * Val(Format(Campo(61).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(9).Caption = Format(Val(Format(Campo(11).Text, "000000000.00")) * Val(Format(Campo(62).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(10).Caption = Format(Val(Format(Campo(12).Text, "000000000.00")) * Val(Format(Campo(63).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(11).Caption = Format(Val(Format(Campo(13).Text, "000000000.00")) * Val(Format(Campo(64).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.SubTotal(12).Caption = Format(Val(Format(Campo(14).Text, "000000000.00")) * Val(Format(Campo(65).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoORO.TotalPrestamo.Caption = "TOTAL REDONDEADO" + Salto + Trim(Format(Val(Format(Campo(16).Text, "0000000000000.00")), "$###,###,##0.00"))
    MBDespliegaPrestamoORO.SubTotal(13).Caption = Format((Val(Format(Campo(2).Text, "000000000.00")) * Val(Format(Campo(49).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(3).Text, "000000000.00")) * Val(Format(Campo(50).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(4).Text, "000000000.00")) * Val(Format(Campo(54).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(5).Text, "000000000.00")) * Val(Format(Campo(55).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(6).Text, "000000000.00")) * Val(Format(Campo(56).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(7).Text, "000000000.00")) * Val(Format(Campo(58).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(8).Text, "000000000.00")) * Val(Format(Campo(59).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(9).Text, "000000000.00")) * Val(Format(Campo(60).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(10).Text, "000000000.00")) * Val(Format(Campo(61).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(11).Text, "000000000.00")) * Val(Format(Campo(62).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(12).Text, "000000000.00")) * Val(Format(Campo(63).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(13).Text, "000000000.00")) * Val(Format(Campo(64).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(14).Text, "000000000.00")) * Val(Format(Campo(65).Text, "000000000.00"))), "$###,##0.00")
    MBDespliegaPrestamoORO.Show 1
End Sub
Private Sub Ley_Click(Index As Integer)
    '----- Despliego Valores por Subtotal
    MBDespliegaPrestamoPLATA.Gramos(0).Caption = Format(Campo(66).Text, "#,##0.00")
    MBDespliegaPrestamoPLATA.Gramos(1).Caption = Format(Campo(67).Text, "#,##0.00")
    MBDespliegaPrestamoPLATA.Gramos(2).Caption = Format(Campo(68).Text, "#,##0.00")
    MBDespliegaPrestamoPLATA.Gramos(3).Caption = Format(Campo(69).Text, "#,##0.00")
    MBDespliegaPrestamoPLATA.Gramos(4).Caption = Format(Campo(70).Text, "#,##0.00")
    MBDespliegaPrestamoPLATA.Gramos(5).Caption = Format(Campo(71).Text, "#,##0.00")
    MBDespliegaPrestamoPLATA.Costo(0).Caption = Format(Campo(72).Text, "$##,##0.00")
    MBDespliegaPrestamoPLATA.Costo(1).Caption = Format(Campo(73).Text, "$##,##0.00")
    MBDespliegaPrestamoPLATA.Costo(2).Caption = Format(Campo(74).Text, "$##,##0.00")
    MBDespliegaPrestamoPLATA.Costo(3).Caption = Format(Campo(75).Text, "$##,##0.00")
    MBDespliegaPrestamoPLATA.Costo(4).Caption = Format(Campo(76).Text, "$##,##0.00")
    MBDespliegaPrestamoPLATA.Costo(5).Caption = Format(Campo(77).Text, "$##,##0.00")
    MBDespliegaPrestamoPLATA.SubTotal(0).Caption = Format(Val(Format(Campo(66).Text, "000000000.00")) * Val(Format(Campo(72).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoPLATA.SubTotal(1).Caption = Format(Val(Format(Campo(67).Text, "000000000.00")) * Val(Format(Campo(73).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoPLATA.SubTotal(2).Caption = Format(Val(Format(Campo(68).Text, "000000000.00")) * Val(Format(Campo(74).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoPLATA.SubTotal(3).Caption = Format(Val(Format(Campo(69).Text, "000000000.00")) * Val(Format(Campo(75).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoPLATA.SubTotal(4).Caption = Format(Val(Format(Campo(70).Text, "000000000.00")) * Val(Format(Campo(76).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoPLATA.SubTotal(5).Caption = Format(Val(Format(Campo(71).Text, "000000000.00")) * Val(Format(Campo(77).Text, "000000000.00")), "$#,###,##0.00")
    MBDespliegaPrestamoPLATA.TotalPrestamo.Caption = "TOTAL REDONDEADO" + Salto + Trim(Format(Val(Format(Campo(16).Text, "0000000000000.00")), "$###,###,##0.00"))
    MBDespliegaPrestamoPLATA.SubTotal(13).Caption = Format((Val(Format(Campo(66).Text, "000000000.00")) * Val(Format(Campo(72).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(67).Text, "000000000.00")) * Val(Format(Campo(73).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(68).Text, "000000000.00")) * Val(Format(Campo(74).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(69).Text, "000000000.00")) * Val(Format(Campo(75).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(70).Text, "000000000.00")) * Val(Format(Campo(76).Text, "000000000.00"))) + _
                                                     (Val(Format(Campo(71).Text, "000000000.00")) * Val(Format(Campo(77).Text, "000000000.00"))), "$###,##0.00")
    MBDespliegaPrestamoPLATA.Show 1
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Quito los colores de los Campos
                QuitoColores
                '----- Recalculo Valores
                CalculaPagos
                '----- Inicializo Valores
                VCotizacion = 0
                '----- Cotizo Préstamo
                If Val(Left(Categoria.Text, 2)) = 1 Then
                   '----- ORO
                   VCotizacion = Redondea(CalculaPrestamoOro())
                End If
                If Val(Left(Categoria.Text, 2)) = 7 Then
                   '----- PLATA
                   VCotizacion = Redondea(CalculaPrestamoPlata())
                End If
                '----- Tipo de Cotización
                VTC = Val(Left(Cotizacion.Text, 2))
                '----- Validación del Nombre del Cliente
                If Len(Trim(Campo(0).Text)) = 0 Then
                   MensajeError "La Captura del Nombre del Cliente es OBLIGATORIA"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Validación del Número del Cliente
                If Val(Cliente.Caption) = 0 Then
                   Mensaje "Favor de Volver a Capturar el Nombre del Cliente" & Salto & _
                           "hasta ver que se le asinge un Número de Cliente"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que el Préstamo MENOR de 10
                If Val(Format(Campo(16).Text, "00000000000000.00")) < 100 And Val(Left(Vencimiento(0).Text, 2)) <> 30 Then
                   Mensaje "NO Puede haber Préstamos MENORES de $100.00 en un" & Salto & _
                           "Plazo MENOR de 30 Días, por favor verifique"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización de Promoción
                If Trim(Promocion.Text) <> "SIN PROMOCION" Then
                   SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                   SWAutorizado = False
                   NoUsuarioAutorizoGLOBAL = 0
                   MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Promociones"
                   MBCapturaUsuario.Show 1
                   DoEvents
                   If SWAutorizado = False Then
                      Mensaje "Usted NO tiene permiso para dar una Promoción"
                      Promocion.Text = "SIN PROMOCION"
                      Promocion_Click
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                   NoUsuarioPromocionesGLOBAL = NoUsuarioAutorizoGLOBAL
                End If
                '----- Valido Bolasa para ORO y BRILLANTES
                If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 2 Then
                   If Vacio(Campo(1).Text) = "S" Then
                      MensajeError "El Número de la Bolsa es Inválido !!!"
                      Campo(1).SetFocus
                      Exit Sub
                   End If
                End If
                '----- Validaciones de Campos Obligatorios
                Select Case Val(Left(Categoria.Text, 2))
                       Case Is = 1
                            '----- O R O
                            If Val(Campo(2).Text) <> 0 And Len(Trim(Campo(15).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 8 Kilates es OBLIGATORIA"
                               Campo(15).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(3).Text) <> 0 And Len(Trim(Campo(17).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 10 Kilates es OBLIGATORIA"
                               Campo(17).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(4).Text) <> 0 And Len(Trim(Campo(18).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 14 Kilates es OBLIGATORIA"
                               Campo(18).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(5).Text) <> 0 And Len(Trim(Campo(19).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 18 Kilates es OBLIGATORIA"
                               Campo(19).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(6).Text) <> 0 And Len(Trim(Campo(20).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 21 Kilates es OBLIGATORIA"
                               Campo(20).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(7).Text) <> 0 And Len(Trim(Campo(21).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Oro Fino es OBLIGATORIA"
                               Campo(21).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(8).Text) <> 0 And Len(Trim(Campo(22).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Medalla es OBLIGATORIA"
                               Campo(22).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(9).Text) = 0 And Val(Campo(10).Text) = 0 And Val(Campo(11).Text) = 0 And Val(Campo(12).Text) = 0 And Val(Campo(13).Text) = 0 And Val(Campo(14).Text) = 0 Then
                               If Val(Campo(2).Text) = 0 And Val(Campo(3).Text) = 0 And Val(Campo(4).Text) = 0 And Val(Campo(5).Text) = 0 And Val(Campo(6).Text) = 0 And Val(Campo(7).Text) = 0 And Val(Campo(8).Text) = 0 Then
                                  MensajeError "La Captura de Gramos es OBLIGATORIA, de al menos un tipo de Kilataje"
                                  Campo(2).SetFocus
                                  Exit Sub
                               End If
                               If Len(Trim(Campo(15).Text)) = 0 And Len(Trim(Campo(17).Text)) = 0 And Len(Trim(Campo(18).Text)) = 0 And Len(Trim(Campo(19).Text)) = 0 And Len(Trim(Campo(20).Text)) = 0 And Len(Trim(Campo(21).Text)) = 0 And Len(Trim(Campo(22).Text)) = 0 Then
                                  MensajeError "La Captura de la Descripción es OBLIGATORIA, de al menos un tipo de Kilataje"
                                  Campo(2).SetFocus
                                  Exit Sub
                               End If
                            End If
                            
                       Case Is = 2
                            '----- B R I L L A N T E S
                            If Val(Campo(23).Text) <> 0 And Len(Trim(Campo(24).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 10 Kilates es OBLIGATORIA"
                               Campo(24).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(25).Text) <> 0 And Len(Trim(Campo(26).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 14 Kilates es OBLIGATORIA"
                               Campo(26).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(27).Text) <> 0 And Len(Trim(Campo(28).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de 18 Kilates es OBLIGATORIA"
                               Campo(28).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(29).Text) <> 0 And Len(Trim(Campo(30).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Plata Paladio es OBLIGATORIA"
                               Campo(30).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(31).Text) <> 0 And Len(Trim(Campo(32).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Platino es OBLIGATORIA"
                               Campo(32).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(33).Text) <> 0 And Len(Trim(Campo(34).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Quilates de Diamante es OBLIGATORIA"
                               Campo(34).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(23).Text) = 0 And Val(Campo(25).Text) = 0 And Val(Campo(27).Text) = 0 And Val(Campo(29).Text) = 0 And Val(Campo(31).Text) = 0 And Val(Campo(33).Text) = 0 Then
                               MensajeError "La Captura de Gramos es OBLIGATORIA, de al menos un tipo de Kilataje"
                               Campo(23).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(24).Text)) = 0 And Len(Trim(Campo(26).Text)) = 0 And Len(Trim(Campo(28).Text)) = 0 And Len(Trim(Campo(30).Text)) = 0 And Len(Trim(Campo(32).Text)) = 0 And Len(Trim(Campo(34).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción es OBLIGATORIA, de al menos un tipo de Kilataje"
                               Campo(23).SetFocus
                               Exit Sub
                            End If
                
                       Case Is = 3
                            '----- R E L O J E S    F I N O S
                            If Len(Trim(Campo(41).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción del Reloj es OBLIGATORIA"
                               Campo(41).SetFocus
                               Exit Sub
                            End If
                
                       Case Is = 4
                            '----- A U T O S   /   M O T O S
                            If Len(Trim(Campo(42).Text)) = 0 Then
                               MensajeError "La Captura de la Marca es OBLIGATORIA"
                               Campo(42).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(43).Text)) = 0 Then
                               MensajeError "La Captura del Tipo es OBLIGATORIA"
                               Campo(43).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(44).Text)) = 0 Then
                               MensajeError "La Captura del Modelo es OBLIGATORIA"
                               Campo(44).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(46).Text)) = 0 Then
                               MensajeError "La Captura del Número de Serie es OBLIGATORIA"
                               Campo(46).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(47).Text)) = 0 Then
                               MensajeError "La Captura del Color es OBLIGATORIA"
                               Campo(47).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(42).Text)) = 0 And Len(Trim(Campo(43).Text)) = 0 And Len(Trim(Campo(44).Text)) = 0 And Len(Trim(Campo(46).Text)) = 0 And Len(Trim(Campo(47).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción es OBLIGATORIA"
                               Campo(42).SetFocus
                               Exit Sub
                            End If
                
                       Case Is = 5
                            '----- A P A R A T O S    E L E C T R O N I C O S
                            If Len(Trim(Campo(52).Text)) = 0 Then
                               MensajeError "La Captura de la Marca del Aparato es OBLIGATORIA"
                               Campo(52).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(89).Text)) = 0 Then
                               MensajeError "La Captura del Modelo del Aparato es OBLIGATORIA"
                               Campo(89).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(90).Text)) = 0 Then
                               MensajeError "La Captura del Número de Serie del Aparato es OBLIGATORIA"
                               Campo(90).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(51).Text)) = 0 Then
                               MensajeError "La Captura del Año del Aparato es OBLIGATORIA"
                               Campo(51).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(91).Text)) = 0 Then
                               MensajeError "La Captura de las Caracteristicas del Aparato es OBLIGATORIA"
                               Campo(91).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(52).Text)) = 0 And Len(Trim(Campo(89).Text)) = 0 And Len(Trim(Campo(90).Text)) = 0 And Len(Trim(Campo(51).Text)) = 0 And Len(Trim(Campo(91).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción es OBLIGATORIA"
                               Campo(52).SetFocus
                               Exit Sub
                            End If
                
                       Case Is = 6
                            '----- V A R I O S
                            If Len(Trim(Campo(53).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción del Préstamo es OBLIGATORIA"
                               Campo(53).SetFocus
                               Exit Sub
                            End If
                
                       Case Is = 7
                            '----- P L A T A
                            If Val(Campo(66).Text) <> 0 And Len(Trim(Campo(83).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de la Ley 500 es OBLIGATORIA"
                               Campo(83).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(67).Text) <> 0 And Len(Trim(Campo(84).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de la Ley 720 es OBLIGATORIA"
                               Campo(84).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(68).Text) <> 0 And Len(Trim(Campo(85).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de la Ley 900 es OBLIGATORIA"
                               Campo(85).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(69).Text) <> 0 And Len(Trim(Campo(86).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de la Ley 925 es OBLIGATORIA"
                               Campo(86).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(70).Text) <> 0 And Len(Trim(Campo(87).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de la Ley 999 es OBLIGATORIA"
                               Campo(87).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(71).Text) <> 0 And Len(Trim(Campo(88).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Joyería Ley 925 es OBLIGATORIA"
                               Campo(88).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(66).Text) = 0 And Val(Campo(67).Text) = 0 And Val(Campo(68).Text) = 0 And Val(Campo(69).Text) = 0 And Val(Campo(70).Text) = 0 And Val(Campo(71).Text) = 0 Then
                               MensajeError "La Captura de Gramos es OBLIGATORIA, de al menos un tipo de Ley de Plata"
                               Campo(66).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(83).Text)) = 0 And Len(Trim(Campo(84).Text)) = 0 And Len(Trim(Campo(85).Text)) = 0 And Len(Trim(Campo(86).Text)) = 0 And Len(Trim(Campo(87).Text)) = 0 And Len(Trim(Campo(88).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción es OBLIGATORIA, de al menos un tipo de Ley de Plata"
                               Campo(83).SetFocus
                               Exit Sub
                            End If
                End Select
                '----- Validación del Importe del Préstamo
                If Val(StripString(Campo(16).Text)) = 0 Then
                   MensajeError "NO se puede generar un Préstamo con importe en CERO"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido Campos Nulos
                If Len(Trim(Campo(15).Text)) = 0 Then Campo(15).Text = " "
                If Len(Trim(Campo(17).Text)) = 0 Then Campo(17).Text = " "
                If Len(Trim(Campo(18).Text)) = 0 Then Campo(18).Text = " "
                If Len(Trim(Campo(19).Text)) = 0 Then Campo(19).Text = " "
                If Len(Trim(Campo(20).Text)) = 0 Then Campo(20).Text = " "
                If Len(Trim(Campo(21).Text)) = 0 Then Campo(21).Text = " "
                If Len(Trim(Campo(22).Text)) = 0 Then Campo(22).Text = " "
                If Len(Trim(Campo(24).Text)) = 0 Then Campo(24).Text = " "
                If Len(Trim(Campo(26).Text)) = 0 Then Campo(26).Text = " "
                If Len(Trim(Campo(28).Text)) = 0 Then Campo(28).Text = " "
                If Len(Trim(Campo(30).Text)) = 0 Then Campo(30).Text = " "
                If Len(Trim(Campo(32).Text)) = 0 Then Campo(32).Text = " "
                If Len(Trim(Campo(34).Text)) = 0 Then Campo(34).Text = " "
                If Len(Trim(Campo(35).Text)) = 0 Then Campo(35).Text = " "
                If Len(Trim(Campo(41).Text)) = 0 Then Campo(41).Text = " "
                If Len(Trim(Campo(42).Text)) = 0 Then Campo(42).Text = " "
                If Len(Trim(Campo(43).Text)) = 0 Then Campo(43).Text = " "
                If Len(Trim(Campo(44).Text)) = 0 Then Campo(44).Text = " "
                If Len(Trim(Campo(45).Text)) = 0 Then Campo(45).Text = " "
                If Len(Trim(Campo(46).Text)) = 0 Then Campo(46).Text = " "
                If Len(Trim(Campo(47).Text)) = 0 Then Campo(47).Text = " "
                If Len(Trim(Campo(48).Text)) = 0 Then Campo(48).Text = " "
                If Len(Trim(Campo(51).Text)) = 0 Then Campo(51).Text = " "
                If Len(Trim(Campo(52).Text)) = 0 Then Campo(52).Text = " "
                If Len(Trim(Campo(53).Text)) = 0 Then Campo(53).Text = " "
                If Len(Trim(Campo(83).Text)) = 0 Then Campo(83).Text = " "
                If Len(Trim(Campo(84).Text)) = 0 Then Campo(84).Text = " "
                If Len(Trim(Campo(85).Text)) = 0 Then Campo(85).Text = " "
                If Len(Trim(Campo(86).Text)) = 0 Then Campo(86).Text = " "
                If Len(Trim(Campo(87).Text)) = 0 Then Campo(87).Text = " "
                If Len(Trim(Campo(88).Text)) = 0 Then Campo(88).Text = " "
                If Len(Trim(Campo(89).Text)) = 0 Then Campo(89).Text = " "
                If Len(Trim(Campo(90).Text)) = 0 Then Campo(90).Text = " "
                If Len(Trim(Campo(91).Text)) = 0 Then Campo(91).Text = " "
                DoEvents
                '----- Confirmar Datos de Boleta
                If Siono("Están los Datos Correctos ?") = True Then
                   '----- Valido si el Usuario tiene Solicitud de Cambio de Caja
                   If CambioCajaGLOBAL = "SI" Then
                      UsuarioPASO = ""
                      MBCapturaCaja.Show 1
                      If UsuarioPASO = "" Then
                         Campo(0).SetFocus
                         Exit Sub
                      End If
                      NoUsuarioCAJA = DameNumeroUsuario(UsuarioPASO)
                   Else
                      NoUsuarioCAJA = NoUsuarioGLOBAL
                   End If
                   Screen.MousePointer = 11
                   '----- Obtengo Días Reales de Vencimiento
                   VDiasCambio = CDate(TFechaVencimiento.Caption) - CDate(FechaSISTEMA)
                   '----- Cálculo Días de Regalo
                   VDiasRegalo = VDiasCambio - Val(Left(Vencimiento(0).Text, 2))
                   '----- Valido Plazos de 1 DIA
                   If Val(Left(Vencimiento(0).Text, 2)) <> 1 Then
                      '***************************************
                      '*      PLAZO DE 30, 15 Y 7 DIAS       *
                      '***************************************
                      '----- Cálculo de Comisiones
                      CAlmacenaje = 0: CAdministracion = 0: CCustodia = 0: CInteresDividido = 0: CIvaInteres = 0
                      CPlazo = DameFactorPlazo(Val(Left(Vencimiento(0).Text, 2)))
                      If CPlazo <> 0 Then
                         '***********************************************************
                         '*      Se Calculan Comisiones en base a Interes REAL      *
                         '***********************************************************
                         CPrestamo = Val(Format(Campo(16).Text, "00000000000000.00"))
                         CInteresTotal = Val(Format((VComisiones / CPrestamo) * 100, "0000000000000.00"))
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
                   Else
                      '************************************************************
                      '*      Calculo de Comisiones    PLAZO DE 1 DIA COMPRA      *
                      '************************************************************
                      CPrestamo = Val(Format(Campo(16).Text, "00000000000000.00"))
                      CInteresTotal = Val(Format((VComisiones / CPrestamo) * 100, "0000000000000.00"))
                      CPTotal = VAlmacenaje + VAdministracion + VCustodia + VInteresDividido + VIvaInteres
                      CAlmacenaje = 0: CAdministracion = 0: CCustodia = 0: CInteresDividido = 0: CIvaInteres = 0
                      CPAlmacenaje = 0: CPAdministracion = 0: CPCustodia = 0: CPInteresDividido = 0: CPIvaInteres = 0
                      CRAlmacenaje = 0: CRAdministracion = 0: CRCustodia = 0: CRInteresDividido = 0: CRIvaInteres = 0
                      '----- Calculo parte Proporcionales de Intereses de la Configuración
                      CPAlmacenaje = Val(Format((VAlmacenaje / CPTotal) * 100, "0000000000000.000000"))
                      CPAdministracion = Val(Format((VAdministracion / CPTotal) * 100, "0000000000000.000000"))
                      CPCustodia = Val(Format((VCustodia / CPTotal) * 100, "0000000000000.000000"))
                      CPInteresDividido = Val(Format((VInteresDividido / CPTotal) * 100, "0000000000000.000000"))
                      CPIvaInteres = Val(Format((VIvaInteres / CPTotal) * 100, "0000000000000.000000"))
                      '----- Calculo Porcentajes para Aplicar al TOTAL de Intereses
                      CRAlmacenaje = Val(Format(CInteresTotal * (CPAlmacenaje / 100), "0000000000000.000000"))
                      CRAdministracion = Val(Format(CInteresTotal * (CPAdministracion / 100), "0000000000000.000000"))
                      CRCustodia = Val(Format(CInteresTotal * (CPCustodia / 100), "0000000000000.000000"))
                      CRInteresDividido = Val(Format(CInteresTotal * (CPInteresDividido / 100), "0000000000000.000000"))
                      CRIvaInteres = Val(Format(CInteresTotal * (CPIvaInteres / 100), "0000000000000.000000"))
                      '----- Divido Intereses TOTALES REALES
                      CAlmacenaje = Val(Format(CPrestamo * (CRAlmacenaje / 100), "0000000000000.00"))
                      CAdministracion = Val(Format(CPrestamo * (CRAdministracion / 100), "0000000000000.00"))
                      CCustodia = Val(Format(CPrestamo * (CRCustodia / 100), "0000000000000.00"))
                      CInteresDividido = Val(Format(CPrestamo * (CRInteresDividido / 100), "0000000000000.00"))
                      CIvaInteres = Val(Format(CPrestamo * (CRIvaInteres / 100), "0000000000000.00"))
                   End If
                   '----- Ajusto Diferencia en Almacenaje
                   CAlmacenaje = CAlmacenaje + Val(Format((VComisiones - (CAlmacenaje + CAdministracion + CCustodia + CInteresDividido + CIvaInteres)), "00000000000000.00"))
                   '----- Verifico si Préstamo es apto para Pago Fácil
                   If Val(Format(Campo(16).Text, "000000000000000.00")) >= MinimoPagoFacilGLOBAL And _
                          Promocion.Text = "SIN PROMOCION" And _
                          Val(Left(Vencimiento(0).Text, 2)) = 30 Then
                      VAceptarPagoFacil = "SI"
                   Else
                      VAceptarPagoFacil = "NO"
                   End If
                   '----- Guardo Boleta
                   FolioSiguiente = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
                   Select Case Val(Left(Categoria.Text, 2))
                          Case Is = 1
                               '----- O R O
                               Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                     "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Cliente.Caption) & ", " & Val(Campo(1).Text) & ", 0, " & Val(Left(Vencimiento(0).Text, 2)) & ", 0, " & Val(StripString(Campo(16).Text)) & ", " & Val(StripString(ValorComercial.Caption)) & ", " & Val(StripString(Comision.Caption)) & ", " & VComisiones & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoInteresPASO & "', '" & IIf(NoUsuarioComisionGLOBAL <> 0, Format(FechaSISTEMA, "yyyymmdd"), " ") & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & Historial(1).Caption & "', '" & Historial(0).Caption & "', " & _
                                     VCotizacion & ", " & Val(Left(Cotizacion.Text, 1)) & ", " & VClasificacion & ", 0, " & Val(Left(Categoria.Text, 2)) & ", " & Val(Campo(2).Text) & ", " & Val(Campo(3).Text) & ", " & Val(Campo(4).Text) & ", " & Val(Campo(5).Text) & ", " & Val(Campo(6).Text) & ", " & Val(Campo(7).Text) & ", " & Val(Campo(8).Text) & ", " & Val(Campo(9).Text) & ", " & Val(Campo(10).Text) & ", " & Val(Campo(11).Text) & ", " & Val(Campo(12).Text) & ", " & Val(Campo(13).Text) & ", " & Val(Campo(14).Text) & ", '" & Campo(15).Text & "', '" & Campo(17).Text & "', '" & Campo(18).Text & "', '" & Campo(19).Text & "', '" & _
                                     Campo(20).Text & "', '" & Campo(21).Text & "', '" & Campo(22).Text & "', '" & DescripcionAdicionalGLOBAL & "', 0, '*', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', " & VDiasRegalo & ", 'NO', 0, " & NoUsuarioVencimientoGLOBAL & ", '" & MotivoVencimientoGLOBAL & "', '" & IIf(NoUsuarioVencimientoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, 0, " & DameNumeroPromocion(Trim(Promocion.Text)) & ", '" & DeterminaHoraServidor() & "', " & NoUsuarioGLOBAL & ", " & _
                                     Val(Format(Campo(49).Text, "0000000000.00")) & ", " & Val(Format(Campo(50).Text, "0000000000.00")) & ", " & Val(Format(Campo(54).Text, "0000000000.00")) & ", " & Val(Format(Campo(55).Text, "0000000000.00")) & ", " & Val(Format(Campo(56).Text, "0000000000.00")) & ", " & Val(Format(Campo(58).Text, "0000000000.00")) & ", " & Val(Format(Campo(59).Text, "0000000000.00")) & ", " & Val(Format(Campo(60).Text, "0000000000.00")) & ", " & Val(Format(Campo(61).Text, "0000000000.00")) & ", " & Val(Format(Campo(62).Text, "0000000000.00")) & ", " & Val(Format(Campo(63).Text, "0000000000.00")) & ", " & Val(Format(Campo(64).Text, "0000000000.00")) & ", " & Val(Format(Campo(65).Text, "0000000000.00")) & ", " & _
                                     CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
                               SCONEXION.Execute (Sql)
                               '------ Inserto Cotización de Boleta
                               Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & VOro(2, VTC) & ", " & VOro(3, VTC) & ", " & VOro(4, VTC) & ", " & VOro(5, VTC) & ", " & VOro(6, VTC) & ", " & _
                                     VOro(7, VTC) & ", " & VOro(8, VTC) & ", " & VOro(9, VTC) & ", " & VOro(10, VTC) & ", " & VOro(11, VTC) & ", " & VOro(12, VTC) & ", " & VOro(13, VTC) & ", " & VOro(14, VTC) & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
                               SCONEXION.Execute (Sql)
                          
                          Case Is = 2
                               '----- B R I L L A N T E S
                               Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                     "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Cliente.Caption) & ", " & Val(Campo(1).Text) & ", 0, " & Val(Left(Vencimiento(0).Text, 2)) & ", 0, " & Val(StripString(Campo(16).Text)) & ", " & Val(StripString(ValorComercial.Caption)) & ", " & Val(StripString(Comision.Caption)) & ", " & VComisiones & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoInteresPASO & "', '" & IIf(NoUsuarioComisionGLOBAL <> 0, Format(FechaSISTEMA, "yyyymmdd"), " ") & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & Historial(1).Caption & "', '" & Historial(0).Caption & "', 0, 0, " & _
                                     VClasificacion & ", 0, " & Val(Left(Categoria.Text, 2)) & ", " & Val(Campo(23).Text) & ", " & Val(Campo(25).Text) & ", " & Val(Campo(27).Text) & ", " & Val(Campo(29).Text) & ", " & Val(Campo(31).Text) & ", " & Val(Campo(33).Text) & ", 0, 0, 0, 0, 0, 0, 0, '" & Campo(24).Text & "', '" & Campo(26).Text & "', '" & Campo(28).Text & "', '" & Campo(30).Text & "', '" & Campo(32).Text & "', '" & Campo(34).Text & "', ' ', '" & Campo(35).Text & "', 0, '*', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', " & VDiasRegalo & ", 'NO', 0, " & NoUsuarioVencimientoGLOBAL & ", '" & MotivoVencimientoGLOBAL & "', '" & IIf(NoUsuarioVencimientoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, 0, " & DameNumeroPromocion(Trim(Promocion.Text)) & ", '" & DeterminaHoraServidor() & "', " & NoUsuarioGLOBAL & ", " & _
                                     Val(Format(Campo(49).Text, "0000000000.00")) & ", " & Val(Format(Campo(50).Text, "0000000000.00")) & ", " & Val(Format(Campo(54).Text, "0000000000.00")) & ", " & Val(Format(Campo(55).Text, "0000000000.00")) & ", " & Val(Format(Campo(56).Text, "0000000000.00")) & ", " & Val(Format(Campo(58).Text, "0000000000.00")) & ", " & Val(Format(Campo(59).Text, "0000000000.00")) & ", " & Val(Format(Campo(60).Text, "0000000000.00")) & ", " & Val(Format(Campo(61).Text, "0000000000.00")) & ", " & Val(Format(Campo(62).Text, "0000000000.00")) & ", " & Val(Format(Campo(63).Text, "0000000000.00")) & ", " & Val(Format(Campo(64).Text, "0000000000.00")) & ", " & Val(Format(Campo(65).Text, "0000000000.00")) & ", " & _
                                     CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
                               SCONEXION.Execute (Sql)
                   
                          Case Is = 3
                               '----- R E L O J E S    F I N O  S
                               Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                     "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Cliente.Caption) & ", " & Val(Campo(1).Text) & ", 0, " & Val(Left(Vencimiento(0).Text, 2)) & ", 0, " & Val(StripString(Campo(16).Text)) & ", " & Val(StripString(ValorComercial.Caption)) & ", " & Val(StripString(Comision.Caption)) & ", " & VComisiones & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoInteresPASO & "', '" & IIf(NoUsuarioComisionGLOBAL <> 0, Format(FechaSISTEMA, "yyyymmdd"), " ") & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & Historial(1).Caption & "', '" & Historial(0).Caption & "', 0, 0, " & _
                                     VClasificacion & ", 0, " & Val(Left(Categoria.Text, 2)) & ", " & Val(Campo(36).Text) & ", " & Val(Campo(37).Text) & ", " & Val(Campo(38).Text) & ", " & Val(Campo(39).Text) & ", " & Val(Campo(40).Text) & ", 0, 0, 0, 0, 0, 0, 0, 0, ' ', ' ', ' ', ' ', ' ', ' ', ' ', '" & Campo(41).Text & "', 0, '*', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', " & VDiasRegalo & ", 'NO', 0, " & NoUsuarioVencimientoGLOBAL & ", '" & MotivoVencimientoGLOBAL & "', '" & IIf(NoUsuarioVencimientoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, 0, " & DameNumeroPromocion(Trim(Promocion.Text)) & ", '" & DeterminaHoraServidor() & "', " & NoUsuarioGLOBAL & ", " & _
                                     Val(Format(Campo(49).Text, "0000000000.00")) & ", " & Val(Format(Campo(50).Text, "0000000000.00")) & ", " & Val(Format(Campo(54).Text, "0000000000.00")) & ", " & Val(Format(Campo(55).Text, "0000000000.00")) & ", " & Val(Format(Campo(56).Text, "0000000000.00")) & ", " & Val(Format(Campo(58).Text, "0000000000.00")) & ", " & Val(Format(Campo(59).Text, "0000000000.00")) & ", " & Val(Format(Campo(60).Text, "0000000000.00")) & ", " & Val(Format(Campo(61).Text, "0000000000.00")) & ", " & Val(Format(Campo(62).Text, "0000000000.00")) & ", " & Val(Format(Campo(63).Text, "0000000000.00")) & ", " & Val(Format(Campo(64).Text, "0000000000.00")) & ", " & Val(Format(Campo(65).Text, "0000000000.00")) & ", " & _
                                     CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
                               SCONEXION.Execute (Sql)
                   
                          Case Is = 4
                               '----- A U T O S  /  M O T O S
                               Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                     "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Cliente.Caption) & ", " & Val(Campo(1).Text) & ", 0, " & Val(Left(Vencimiento(0).Text, 2)) & ", 0, " & Val(StripString(Campo(16).Text)) & ", " & Val(StripString(ValorComercial.Caption)) & ", " & Val(StripString(Comision.Caption)) & ", " & VComisiones & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoInteresPASO & "', '" & IIf(NoUsuarioComisionGLOBAL <> 0, Format(FechaSISTEMA, "yyyymmdd"), " ") & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & Historial(1).Caption & "', '" & Historial(0).Caption & "', 0, 0, " & _
                                     VClasificacion & ", 0, " & Val(Left(Categoria.Text, 2)) & ", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, '" & Campo(42).Text & "', '" & Campo(43).Text & "', '" & Campo(44).Text & "', '" & Campo(45).Text & "', '" & Campo(46).Text & "', '" & Campo(47).Text & "', ' ', '" & Campo(48).Text & "', 0, '*', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', " & VDiasRegalo & ", 'NO', 0, " & NoUsuarioVencimientoGLOBAL & ", '" & MotivoVencimientoGLOBAL & "', '" & IIf(NoUsuarioVencimientoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, 0, " & DameNumeroPromocion(Trim(Promocion.Text)) & ", '" & DeterminaHoraServidor() & "', " & NoUsuarioGLOBAL & ", " & _
                                     Val(Format(Campo(49).Text, "0000000000.00")) & ", " & Val(Format(Campo(50).Text, "0000000000.00")) & ", " & Val(Format(Campo(54).Text, "0000000000.00")) & ", " & Val(Format(Campo(55).Text, "0000000000.00")) & ", " & Val(Format(Campo(56).Text, "0000000000.00")) & ", " & Val(Format(Campo(58).Text, "0000000000.00")) & ", " & Val(Format(Campo(59).Text, "0000000000.00")) & ", " & Val(Format(Campo(60).Text, "0000000000.00")) & ", " & Val(Format(Campo(61).Text, "0000000000.00")) & ", " & Val(Format(Campo(62).Text, "0000000000.00")) & ", " & Val(Format(Campo(63).Text, "0000000000.00")) & ", " & Val(Format(Campo(64).Text, "0000000000.00")) & ", " & Val(Format(Campo(65).Text, "0000000000.00")) & ", " & _
                                     CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
                               SCONEXION.Execute (Sql)
                          
                          Case Is = 5
                               '----- A P A R A T O S    E L E C T R O N I C O S
                               Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                     "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Cliente.Caption) & ", " & Val(Campo(1).Text) & ", 0, " & Val(Left(Vencimiento(0).Text, 2)) & ", 0, " & Val(StripString(Campo(16).Text)) & ", " & Val(StripString(ValorComercial.Caption)) & ", " & Val(StripString(Comision.Caption)) & ", " & VComisiones & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoInteresPASO & "', '" & IIf(NoUsuarioComisionGLOBAL <> 0, Format(FechaSISTEMA, "yyyymmdd"), " ") & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & Historial(0).Caption & "', '" & Historial(1).Caption & "', 0, 0, " & _
                                     VClasificacion & ", 0, " & Val(Left(Categoria.Text, 2)) & ", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, '" & Campo(52).Text & "', '" & Campo(89).Text & "', '" & Campo(90).Text & "', '" & Campo(51).Text & "', ' ', ' ', ' ', '" & Campo(91).Text & "', " & DameNumeroTipoAparato(TipoAparatos.Text) & ", 'NO', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', " & PromocionPASO & ", 'NO', 0, 0, '*', ' ', 0, 0, " & DameNumeroPromocion(Trim(Promocion.Text)) & ", '" & DeterminaHoraServidor() & "', " & NoUsuarioGLOBAL & ", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, " & _
                                     CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
                               SCONEXION.Execute (Sql)
                   
                          Case Is = 6
                               '----- V A R I O S
                               Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                     "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Cliente.Caption) & ", " & Val(Campo(1).Text) & ", 0, " & Val(Left(Vencimiento(0).Text, 2)) & ", 0, " & Val(StripString(Campo(16).Text)) & ", " & Val(StripString(ValorComercial.Caption)) & ", " & Val(StripString(Comision.Caption)) & ", " & VComisiones & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoInteresPASO & "', '" & IIf(NoUsuarioComisionGLOBAL <> 0, Format(FechaSISTEMA, "yyyymmdd"), " ") & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & Historial(1).Caption & "', '" & Historial(0).Caption & "', 0, 0, " & _
                                     VClasificacion & ", 0, " & Val(Left(Categoria.Text, 2)) & ", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ' ', ' ', ' ', ' ', ' ', ' ', ' ', '" & Campo(53) & "', 0, '*', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', " & VDiasRegalo & ", 'NO', 0, " & NoUsuarioVencimientoGLOBAL & ", '" & MotivoVencimientoGLOBAL & "', '" & IIf(NoUsuarioVencimientoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, 0, " & DameNumeroPromocion(Trim(Promocion.Text)) & ", '" & DeterminaHoraServidor() & "', " & NoUsuarioGLOBAL & ", " & _
                                     Val(Format(Campo(49).Text, "0000000000.00")) & ", " & Val(Format(Campo(50).Text, "0000000000.00")) & ", " & Val(Format(Campo(54).Text, "0000000000.00")) & ", " & Val(Format(Campo(55).Text, "0000000000.00")) & ", " & Val(Format(Campo(56).Text, "0000000000.00")) & ", " & Val(Format(Campo(58).Text, "0000000000.00")) & ", " & Val(Format(Campo(59).Text, "0000000000.00")) & ", " & Val(Format(Campo(60).Text, "0000000000.00")) & ", " & Val(Format(Campo(61).Text, "0000000000.00")) & ", " & Val(Format(Campo(62).Text, "0000000000.00")) & ", " & Val(Format(Campo(63).Text, "0000000000.00")) & ", " & Val(Format(Campo(64).Text, "0000000000.00")) & ", " & Val(Format(Campo(65).Text, "0000000000.00")) & ", " & _
                                     CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
                               SCONEXION.Execute (Sql)
                          
                          Case Is = 7
                               '----- P L A T A
                               Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, " & _
                                     "NoUsuarioVencimiento, MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                                     "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Cliente.Caption) & ", " & Val(Campo(1).Text) & ", 0, " & Val(Left(Vencimiento(0).Text, 2)) & ", 0, " & Val(StripString(Campo(16).Text)) & ", " & Val(StripString(ValorComercial.Caption)) & ", " & Val(StripString(Comision.Caption)) & ", " & VComisiones & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoInteresPASO & "', '" & IIf(NoUsuarioComisionGLOBAL <> 0, Format(FechaSISTEMA, "yyyymmdd"), " ") & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & Historial(1).Caption & "', '" & Historial(0).Caption & "', " & _
                                     VCotizacion & ", " & Val(Left(Cotizacion.Text, 1)) & ", " & VClasificacion & ", 0, " & Val(Left(Categoria.Text, 2)) & ", " & Val(Campo(66).Text) & ", " & Val(Campo(67).Text) & ", " & Val(Campo(68).Text) & ", " & Val(Campo(69).Text) & ", " & Val(Campo(70).Text) & ", " & Val(Campo(71).Text) & ", " & Val(Campo(78).Text) & ", " & Val(Campo(79).Text) & ", " & Val(Campo(80).Text) & ", " & Val(Campo(81).Text) & ", " & Val(Campo(82).Text) & ", 0, 0, '" & Campo(83).Text & "', '" & Campo(84).Text & "', '" & Campo(85).Text & "', '" & Campo(86).Text & "', '" & _
                                     Campo(87).Text & "', '" & Campo(88).Text & "', ' ', '" & DescripcionAdicionalGLOBAL & "', 0, '*', " & NumeroCAJA & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', " & VDiasRegalo & ", 'NO', 0, " & NoUsuarioVencimientoGLOBAL & ", '" & MotivoVencimientoGLOBAL & "', '" & IIf(NoUsuarioVencimientoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, 0, " & DameNumeroPromocion(Trim(Promocion.Text)) & ", '" & DeterminaHoraServidor() & "', " & NoUsuarioGLOBAL & ", " & _
                                     Val(Format(Campo(72).Text, "0000000000.00")) & ", " & Val(Format(Campo(73).Text, "0000000000.00")) & ", " & Val(Format(Campo(74).Text, "0000000000.00")) & ", " & Val(Format(Campo(75).Text, "0000000000.00")) & ", " & Val(Format(Campo(76).Text, "0000000000.00")) & ", " & Val(Format(Campo(77).Text, "0000000000.00")) & ", 0, 0, 0, 0, 0, 0, 0, " & _
                                     CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
                               SCONEXION.Execute (Sql)
                   End Select
                   '----- Guardo Movimiento de Caja
                   Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 0, 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, " & Val(StripString(Campo(16).Text)) & ", " & VComisiones & ", 0, 0, 0, 0, 0, 0, " & Val(StripString(Campo(16).Text)) & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Próximo Vencimiento
                   Sql = "INSERT INTO SICAEBoletasTradicional(NoSucursal, Folio, Refrendo, FechaMovimiento, FechaVencimiento, DiasReales, Capital, Interes, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, FechaAlta, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(Format(TFechaVencimiento.Caption), "yyyymmdd") & "', " & VDiasCambio & ", " & Val(StripString(Campo(16).Text)) & ", " & VComisiones & ", 'PE', " & NoUsuarioCAJA & ", 0, '*', ' ', ' ', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                         CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ")"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Promoción de Boleta
                   If Trim(Promocion.Text) <> "SIN PROMOCION" Then
                      Sql = "INSERT INTO SICAEBoletasPromociones(NoSucursal, Folio, NoUsuario, NoUsuarioPromocion, FechaPromocion, HoraPromocion) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & NoUsuarioCAJA & ", " & NoUsuarioPromocionesGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Guardo Boleta por Imprimir
                   Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR')"
                   SCONEXION.Execute (Sql)
                   Screen.MousePointer = 0
                   '----- Imprimo el Ticket de Aparatos
                   If ConTICKET = "SI" Then
                      If Val(Left(Categoria.Text, 2)) = 5 Then
                         If Val(Left(Vencimiento(0).Text, 2)) <> 1 Then
                            ImprimeTicketAparato FolioSiguiente
                         End If
                      End If
                   End If
                   '----- Imprimo el Ticket de Venta de Oro
                   If ConTICKET = "SI" Then
                      If Val(Left(Vencimiento(0).Text, 2)) = 1 Then
                         If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 7 Then
                            '----- Compra de ORO / PLATA
                            ImprimeTicketCompraOroPlata FolioSiguiente, Val(Left(Categoria.Text, 2))
                         Else
                            '----- Compra de APARATO
                            ImprimeTicketCompraAparato FolioSiguiente
                         End If
                      End If
                   End If
                   '----- Imprimo el Ticket de Pago Fácil
                   If ConTICKET = "SI" Then
                      If Val(Left(Vencimiento(0).Text, 2)) <> 1 Then
                         ImprimeTicketPagoFacil FolioSiguiente, Format(TFechaVencimiento.Caption, "dd-mmm-yyyy"), Val(StripString(Campo(16).Text)), VAceptarPagoFacil
                      End If
                   End If
                   '----- Despliego el Número de Folio Asignado
                   DoEvents
                   MBBoletaAsignada.LMetodo.Caption = "PRESTAMO TRADICIONAL"
                   MBBoletaAsignada.LFolio.Caption = FolioSiguiente
                   If VCargaBoleta = False Then
                      MBBoletaAsignada.LImporte.Caption = "Importe del Préstamo"
                      MBBoletaAsignada.LPrestamo.Caption = Campo(16).Text
                   Else
                      MBBoletaAsignada.LImporte.Caption = "Importe del Préstamo"
                      MBBoletaAsignada.LPrestamo.Caption = "NO SE ENTREGA EFECTIVO"
                   End If
                   MBBoletaAsignada.Show 1
                   DoEvents
                   '----- Captura Denominación de BILLETE / MONEDA
                   If VCargaBoleta = False Then
                      CantidadImportePASO = Val(Format(Campo(16).Text, "00000000000000.00"))
                      MensajePASO = "SI"
                      NoCajaPASO = NumeroCAJA
                      ProvienePASO = "PRESTAMOS TRADICIONAL"
                      TipoPASO = "SALIDA"
                      SignoPASO = "-"
                      FolioMovimientoPASO = FolioSiguiente
                      PagoPASO = 0
                      CambioPASO = 0
                      MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                      MBCapturaDenominacion.LImporte.Caption = Campo(16).Text
                      MBCapturaDenominacion.Show 1
                      DoEvents
                   End If
                   Campo(0).BackColor = YELLOW
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Inicializo Valores
                Limpiar
                '----- Despliega Cotización de ORO o PLATA
                If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 7 Then
                   If Val(Left(Categoria.Text, 2)) = 1 Then
                      DespliegaCotizacionORO
                   Else
                      DespliegaCotizacionPLATA
                   End If
                   Campo(16).Enabled = False
                Else
                   Campo(16).Enabled = True
                End If
                Campo(0).SetFocus
                
           Case Is = 2
                '------ Inicializo Valores
                Limpiar
                '----- Despliega Cotización de ORO o PLATA
                If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 7 Then
                   If Val(Left(Categoria.Text, 2)) = 1 Then
                      DespliegaCotizacionORO
                   Else
                      DespliegaCotizacionPLATA
                   End If
                   Campo(16).Enabled = False
                Else
                   Campo(16).Enabled = True
                End If
                Campo(0).SetFocus
                
           Case Is = 3
                '----- Historial del Cliente
                VCliente = Campo(0).Text
                Campo(0).Text = ""
                MBUtileriasProcesosHistorialCliente.Show 1
                Campo(0).Text = VCliente
                '----- Despliega Cotización de ORO o PLATA
                If Val(Left(Categoria.Text, 2)) = 1 Or Val(Left(Categoria.Text, 2)) = 7 Then
                   If Val(Left(Categoria.Text, 2)) = 1 Then
                      DespliegaCotizacionORO
                   Else
                      DespliegaCotizacionPLATA
                   End If
                   Campo(16).Enabled = False
                Else
                   Campo(16).Enabled = True
                End If
                Campo(0).SetFocus
                      
           Case Is = 4
                '------ Salir de la Opcion
                Unload Me
    End Select
End Sub
Private Sub Promocion_Click()
    '----- Obtengo Datos de Promociones
    PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
    InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
    CambioComisionPASO = DameCambioInteresPromocion(Trim(Promocion.Text))
    '----- Cambio Comisión a Original
    DeterminaComision
    Comision.Caption = Format(VComision, "##0.00")
    '----- Calculo Próximo Vencimiento
    If Val(Left(Vencimiento(0).Text, 2)) <> 1 Then
       VFechaVencimiento = DameFechaVencimientoTradicional(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")) + PromocionPASO, Val(Left(Vencimiento(0).Text, 2)), VFestivo)
    Else
       VFechaVencimiento = CDate(FechaSISTEMA)
    End If
    '----- Obtengo Días Reales de Vencimiento
    VDiasCambio = VFechaVencimiento - CDate(FechaSISTEMA)
    '----- Calculo Días Reales
    VDias.Caption = VDiasCambio & " Días"
    '----- Despliego Nueva Fecha de Vencimiento
    TFechaVencimiento.Caption = Format(VFechaVencimiento, "dd-mmm-yyyy")
    '----- Calculo Pagos
    CalculaPagos
End Sub
Private Sub Promocion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Promocion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub TipoAparatos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoAparatos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
    End Select
End Sub
Private Sub CargoCategorias()
    '----- Cargo Categorías
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Agrego Categoría
             Categoria.AddItem Format(D0!NoCategoria, "00") + ": " + Trim(D0!NombreCategoria)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Categoria.ListIndex = 0
    End If
End Sub
Private Sub CargoPromociones()
    '----- Cargo Promociones
    Sql = "SELECT * FROM SICAECatalogoPromociones WHERE Actividad = 1 ORDER BY NoPromocion"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Agrego Promoción
             Promocion.AddItem Trim(D0!NombrePromocion)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Promocion.ListIndex = 0
    End If
End Sub
Private Sub CargoTiposAparatos()
    '----- Cargo Tipos de Aparatos
    Sql = "SELECT * FROM SICAECatalogoTiposAparatos ORDER BY NombreTipoAparato"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Agrego Tipo de Aparato
             TipoAparatos.AddItem Trim(D0!NombreTipoAparato)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       TipoAparatos.ListIndex = 0
    End If
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VComision = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VComisionOriginal = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VAvaluo = IIf(IsNull(D0!Avaluo), 0, D0!Avaluo)
       VFestivo = IIf(IsNull(D0!TomarFestivos), "N0", Trim(D0!TomarFestivos))
       VAlmacenaje = IIf(IsNull(D0!Almacenaje), 0, D0!Almacenaje)
       VAdministracion = IIf(IsNull(D0!Administracion), 0, D0!Administracion)
       VCustodia = IIf(IsNull(D0!Custodia), 0, D0!Custodia)
       VInteresDividido = IIf(IsNull(D0!InteresDividido), 0, D0!InteresDividido)
       VIvaInteres = IIf(IsNull(D0!IvaInteres), 0, D0!IvaInteres)
    Else
       VComision = 0: VAvaluo = 0: VFestivo = "NO": VComisionOriginal = 0
       VAlmacenaje = 0: VAdministracion = 0: VCustodia = 0: VInteresDividido = 0: VIvaInteres = 0
    End If
End Sub
Private Sub CalculaPagos()
    '----- Determino Valor Comercial
    ValorComercial.Caption = Format(Val(StripString(Campo(16).Text)) * (1 + (VAvaluo / 100)), "$###,###,##0.00")
    '----- Determino Comisión para Cálculo
    Comision.Caption = Format(VComision, "##0.00")
    '----- Obtengo Valores para Calculo
    VPrestamo = Val(Format(Campo(16).Text, "00000000000000.00"))
    '----- Determino Comisión
    VComisiones = VPrestamo * (VComision / 100)
    Comisiones.Caption = Format(VComisiones, "$###,###,##0.00")
    '----- Calculo Total a Pagar
    VTotal = VPrestamo * (1 + (VComision / 100))
    Total.Caption = Format(VTotal, "$###,###,##0.00")
End Sub
Private Sub VerificaCliente(NC As String)
    '----- Busco Clientes
    Verificando.Visible = True
    DoEvents
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente = '" & NC & "' ORDER BY NombreCliente"
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = True Then
       '----- Despliego Grid de Selección
       Set D3 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoClientes WHERE NombreCliente LIKE '" & CaracterBUSQUEDA & NC & CaracterBUSQUEDA & "' ORDER BY NombreCliente"
       D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       '---- Verifico si hubo Clientes con el mismo nombre
       If Datavacio(D3, "") = True Then
          '----- Captura de Cliente
          NumeroClienteNUEVO = 0
          NombreClienteNUEVO = Campo(0).Text
          IdentClienteNUEVO = Identificacion.Caption
          ClasClienteNUEVO = 0
          AltaClienteNUEVO = True
          NumeroClienteEDICION = 0
          ClienteEDICION = False
          '----- Muestro Pantalla de Captura de Clientes
          MBCatalogosClientes.Show 1
          DoEvents
          '----- Verifico que se haya Capturado Cliente
          If NumeroClienteNUEVO <> 0 Then
             '----- Actualizo Valores en caso de haber un Cambio
             Campo(0).Text = NombreClienteNUEVO
             Identificacion.Caption = IdentClienteNUEVO
             Cliente.Caption = NumeroClienteNUEVO
             TipoCliente.Caption = DameClasificacionClienteCORTO(DameNumeroClasificacionCliente(Val(Cliente.Caption)))
             DoEvents
          Else
             Verificando.Visible = False
             DoEvents
             Campo(0).SetFocus
             Exit Sub
          End If
       Else
          '----- Muestro Catálogo de Clientes
          VarPaso10 = Campo(0).Text
          VarPaso11 = ""
          VarPaso12 = ""
          VarPaso14 = ""
          MBMuestraCatalogoClientes.Show 1
          If Vacio(VarPaso12) = "S" Then
             Verificando.Visible = False
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Selecciono Cliente
          Campo(0).Text = VarPaso12
          Identificacion.Caption = VarPaso14
          Cliente.Caption = VarPaso11
          TipoCliente.Caption = DameClasificacionClienteCORTO(DameNumeroClasificacionCliente(Val(Cliente.Caption)))
          '----- Paso al siguiente Campo
          Campo(1).SetFocus
       End If
    Else
       '----- Obtengo Número de Cliente
       Cliente.Caption = IIf(IsNull(D0!NoCliente), 0, D0!NoCliente)
       '----- Determino el Tipo de Cliente
       VClasificacion = IIf(IsNull(D0!Clasificacion), 0, D0!Clasificacion)
       '----- Obtengo Identificación del Catálogo de Clientes
       Identificacion.Caption = IIf(IsNull(D0!Identificacion), "", Trim(D0!Identificacion))
       '----- Tipo de Cliente
       TipoCliente.Caption = DameClasificacionClienteCORTO(DameNumeroClasificacionCliente(Val(Cliente.Caption)))
    End If
    Verificando.Visible = False
    DoEvents
    If Campo(1).Enabled = True Then Campo(1).SetFocus
End Sub
Private Sub Limpiar()
    '----- Inicializo Valores
    NoUsuarioCAJA = 0
    VAceptarPagoFacil = "NO"
    Verificando.Visible = False
    VCargaBoleta = False
    VPrestamoAnterior = 0
    SWStopCotiza = True
    SWStopCliente = True
    Vencimiento(0).Enabled = True
    FolioPASO = 0
    RefrendoPASO = 0
    PromocionPASO = 0
    CambioComisionPASO = 0
    VSugeridoANT = 0
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = "0.00"
    Campo(3).Text = "0.00"
    Campo(4).Text = "0.00"
    Campo(5).Text = "0.00"
    Campo(6).Text = "0.00"
    Campo(7).Text = "0.00"
    Campo(8).Text = "0.00"
    Campo(9).Text = "0"
    Campo(10).Text = "0"
    Campo(11).Text = "0"
    Campo(12).Text = "0"
    Campo(13).Text = "0"
    Campo(14).Text = "0"
    Campo(15).Text = ""
    Campo(16).Text = "0.00"
    Campo(17).Text = ""
    Campo(18).Text = ""
    Campo(19).Text = ""
    Campo(20).Text = ""
    Campo(21).Text = ""
    Campo(22).Text = ""
    Campo(23).Text = "0.00"
    Campo(24).Text = ""
    Campo(25).Text = "0.00"
    Campo(26).Text = ""
    Campo(27).Text = "0.00"
    Campo(28).Text = ""
    Campo(29).Text = "0.00"
    Campo(30).Text = ""
    Campo(31).Text = "0.00"
    Campo(32).Text = ""
    Campo(33).Text = "0.00"
    Campo(34).Text = ""
    Campo(35).Text = ""
    Campo(36).Text = "0.00"
    Campo(37).Text = "0.00"
    Campo(38).Text = "0.00"
    Campo(39).Text = "0.00"
    Campo(40).Text = "0.00"
    Campo(41).Text = ""
    Campo(42).Text = ""
    Campo(43).Text = ""
    Campo(44).Text = ""
    Campo(45).Text = ""
    Campo(46).Text = ""
    Campo(47).Text = ""
    Campo(48).Text = ""
    Campo(51).Text = ""
    Campo(52).Text = ""
    Campo(53).Text = ""
    Campo(49).Text = "0.00"
    Campo(50).Text = "0.00"
    Campo(54).Text = "0.00"
    Campo(55).Text = "0.00"
    Campo(56).Text = "0.00"
    Campo(58).Text = "0.00"
    Campo(59).Text = "0.00"
    Campo(60).Text = "0.00"
    Campo(61).Text = "0.00"
    Campo(62).Text = "0.00"
    Campo(63).Text = "0.00"
    Campo(64).Text = "0.00"
    Campo(65).Text = "0.00"
    Campo(66).Text = "0.00"
    Campo(67).Text = "0.00"
    Campo(68).Text = "0.00"
    Campo(69).Text = "0.00"
    Campo(70).Text = "0.00"
    Campo(71).Text = "0.00"
    Campo(72).Text = "0.00"
    Campo(73).Text = "0.00"
    Campo(74).Text = "0.00"
    Campo(75).Text = "0.00"
    Campo(76).Text = "0.00"
    Campo(77).Text = "0.00"
    Campo(78).Text = "0"
    Campo(79).Text = "0"
    Campo(80).Text = "0"
    Campo(81).Text = "0"
    Campo(82).Text = "0"
    Campo(83).Text = ""
    Campo(84).Text = ""
    Campo(85).Text = ""
    Campo(86).Text = ""
    Campo(87).Text = ""
    Campo(88).Text = ""
    Campo(89).Text = ""
    Campo(90).Text = ""
    Campo(91).Text = ""
    TipoCliente.Caption = ""
    ValorComercial.Caption = "$0.00"
    Comision.Caption = "0.00"
    Comisiones.Caption = "$0.00"
    Total.Caption = "$0.00"
    Historial(0).Caption = ""
    Historial(1).Caption = ""
    Historial(2).Caption = ""
    Cliente.Caption = ""
    Identificacion.Caption = ""
    Vencimiento(0).ListIndex = 0
    If Vacio(Promocion.Text) = "N" Then Promocion.ListIndex = 0
    Vencimiento_Click 0
    DescripcionAdicionalGLOBAL = "*"
    '----- Establezco Controles
    FBoleta.Enabled = False
    FCliente.Enabled = True
    FOro.Enabled = True
    FBrillantes.Visible = False
    FRelojes.Visible = False
    FAutos.Visible = False
    FAparatos.Visible = False
    FVarios.Visible = False
    FBrillantes.Enabled = False
    FRelojes.Enabled = False
    FAutos.Enabled = False
    FAparatos.Enabled = False
    FVarios.Enabled = False
    FPlata.Enabled = False
    FPeriodo.Enabled = True
    FPrestamo.Enabled = True
    Categoria.ListIndex = 0
    Vencimiento(0).ListIndex = 0
    Cotizacion.ListIndex = 0
    CantidadPASO = 0
    MotivoPASO = "*"
    MotivoInteresPASO = "*"
    NoUsuarioAutorizoGLOBAL = 0
    NoUsuarioComisionGLOBAL = 0
    NoUsuarioVencimientoGLOBAL = 0
    MotivoVencimientoGLOBAL = "*"
    DiasVencimientoGLOBAL = 0
    VFechaVencimiento = CDate(FechaSISTEMA)
    VCliente = ""
    VDiasCambio = 0
    '----- Obtengo Parámetros
    ObtengoParametros
    '----- Determino Comisión para Cálculo
    Comision.Caption = Format(VComision, "##0.00")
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
    DoEvents
End Sub
Private Sub CargoCotizaciones()
    '----- Cargo las Cotizaciones del Oro y las Monedas de Oro
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionOro WHERE SysKey = 1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VOro(2, 1) = IIf(IsNull(D1!CG8K1), 0, D1!CG8K1)
       VOro(2, 2) = IIf(IsNull(D1!CG8K2), 0, D1!CG8K2)
       VOro(2, 3) = IIf(IsNull(D1!CG8K3), 0, D1!CG8K3)
       VOro(2, 4) = IIf(IsNull(D1!CG8K4), 0, D1!CG8K4)
       VOro(3, 1) = IIf(IsNull(D1!CG10K1), 0, D1!CG10K1)
       VOro(3, 2) = IIf(IsNull(D1!CG10K2), 0, D1!CG10K2)
       VOro(3, 3) = IIf(IsNull(D1!CG10K3), 0, D1!CG10K3)
       VOro(3, 4) = IIf(IsNull(D1!CG10K4), 0, D1!CG10K4)
       VOro(4, 1) = IIf(IsNull(D1!CG14K1), 0, D1!CG14K1)
       VOro(4, 2) = IIf(IsNull(D1!CG14K2), 0, D1!CG14K2)
       VOro(4, 3) = IIf(IsNull(D1!CG14K3), 0, D1!CG14K3)
       VOro(4, 4) = IIf(IsNull(D1!CG14K4), 0, D1!CG14K4)
       VOro(5, 1) = IIf(IsNull(D1!CG18K1), 0, D1!CG18K1)
       VOro(5, 2) = IIf(IsNull(D1!CG18K2), 0, D1!CG18K2)
       VOro(5, 3) = IIf(IsNull(D1!CG18K3), 0, D1!CG18K3)
       VOro(5, 4) = IIf(IsNull(D1!CG18K4), 0, D1!CG18K4)
       VOro(6, 1) = IIf(IsNull(D1!CG21K1), 0, D1!CG21K1)
       VOro(6, 2) = IIf(IsNull(D1!CG21K2), 0, D1!CG21K2)
       VOro(6, 3) = IIf(IsNull(D1!CG21K3), 0, D1!CG21K3)
       VOro(6, 4) = IIf(IsNull(D1!CG21K4), 0, D1!CG21K4)
       VOro(7, 1) = IIf(IsNull(D1!CGOroFino1), 0, D1!CGOroFino1)
       VOro(7, 2) = IIf(IsNull(D1!CGOroFino2), 0, D1!CGOroFino2)
       VOro(7, 3) = IIf(IsNull(D1!CGOroFino3), 0, D1!CGOroFino3)
       VOro(7, 4) = IIf(IsNull(D1!CGOroFino4), 0, D1!CGOroFino4)
       VOro(8, 1) = IIf(IsNull(D1!CGMedalla1), 0, D1!CGMedalla1)
       VOro(8, 2) = IIf(IsNull(D1!CGMedalla2), 0, D1!CGMedalla2)
       VOro(8, 3) = IIf(IsNull(D1!CGMedalla3), 0, D1!CGMedalla3)
       VOro(8, 4) = IIf(IsNull(D1!CGMedalla4), 0, D1!CGMedalla4)
       VOro(9, 1) = IIf(IsNull(D1!CM21), 0, D1!CM21)
       VOro(9, 2) = IIf(IsNull(D1!CM22), 0, D1!CM22)
       VOro(9, 3) = IIf(IsNull(D1!CM23), 0, D1!CM23)
       VOro(9, 4) = IIf(IsNull(D1!CM24), 0, D1!CM24)
       VOro(10, 1) = IIf(IsNull(D1!CM251), 0, D1!CM251)
       VOro(10, 2) = IIf(IsNull(D1!CM252), 0, D1!CM252)
       VOro(10, 3) = IIf(IsNull(D1!CM253), 0, D1!CM253)
       VOro(10, 4) = IIf(IsNull(D1!CM254), 0, D1!CM254)
       VOro(11, 1) = IIf(IsNull(D1!CM51), 0, D1!CM51)
       VOro(11, 2) = IIf(IsNull(D1!CM52), 0, D1!CM52)
       VOro(11, 3) = IIf(IsNull(D1!CM53), 0, D1!CM53)
       VOro(11, 4) = IIf(IsNull(D1!CM54), 0, D1!CM54)
       VOro(12, 1) = IIf(IsNull(D1!CM101), 0, D1!CM101)
       VOro(12, 2) = IIf(IsNull(D1!CM102), 0, D1!CM102)
       VOro(12, 3) = IIf(IsNull(D1!CM103), 0, D1!CM103)
       VOro(12, 4) = IIf(IsNull(D1!CM104), 0, D1!CM104)
       VOro(13, 1) = IIf(IsNull(D1!CM201), 0, D1!CM201)
       VOro(13, 2) = IIf(IsNull(D1!CM202), 0, D1!CM202)
       VOro(13, 3) = IIf(IsNull(D1!CM203), 0, D1!CM203)
       VOro(13, 4) = IIf(IsNull(D1!CM204), 0, D1!CM204)
       VOro(14, 1) = IIf(IsNull(D1!CM501), 0, D1!CM501)
       VOro(14, 2) = IIf(IsNull(D1!CM502), 0, D1!CM502)
       VOro(14, 3) = IIf(IsNull(D1!CM503), 0, D1!CM503)
       VOro(14, 4) = IIf(IsNull(D1!CM504), 0, D1!CM504)
    Else
       For I = 2 To 14
           VOro(I, 1) = 0
           VOro(I, 2) = 0
           VOro(I, 3) = 0
           VOro(I, 4) = 0
       Next I
    End If
    '----- Cargo las Cotizaciones de Plata
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionPlata WHERE SysKey = 1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VPlata(1) = IIf(IsNull(D1!Ley500), 0, D1!Ley500)
       VPlata(2) = IIf(IsNull(D1!Ley720), 0, D1!Ley720)
       VPlata(3) = IIf(IsNull(D1!Ley900), 0, D1!Ley900)
       VPlata(4) = IIf(IsNull(D1!Ley925), 0, D1!Ley925)
       VPlata(5) = IIf(IsNull(D1!Ley999), 0, D1!Ley999)
       VPlata(6) = IIf(IsNull(D1!Joyeria925), 0, D1!Joyeria925)
    Else
       VPlata(1) = 0
       VPlata(2) = 0
       VPlata(3) = 0
       VPlata(4) = 0
       VPlata(5) = 0
       VPlata(6) = 0
    End If
End Sub
Function QuitoColores()
    '----- Quito Colores
    For I = 0 To 48
        Campo(I).BackColor = WHITE
    Next I
    Campo(51).BackColor = WHITE
    Campo(52).BackColor = WHITE
    Campo(53).BackColor = WHITE
End Function
Function DefinoTabIndex()
    '----- Defino el Tab Index de cada Campo
    Campo(0).TabIndex = 0
    Campo(1).TabIndex = 1
    Categoria.TabIndex = 2
    Cotizacion.TabIndex = 3
    '----- Categoría ORO
    Campo(2).TabIndex = 4
    Campo(49).TabIndex = 5
    Campo(15).TabIndex = 6
    Campo(3).TabIndex = 7
    Campo(50).TabIndex = 8
    Campo(17).TabIndex = 9
    Campo(4).TabIndex = 10
    Campo(54).TabIndex = 11
    Campo(18).TabIndex = 12
    Campo(5).TabIndex = 13
    Campo(55).TabIndex = 14
    Campo(19).TabIndex = 15
    Campo(6).TabIndex = 16
    Campo(56).TabIndex = 17
    Campo(20).TabIndex = 18
    Campo(7).TabIndex = 19
    Campo(58).TabIndex = 20
    Campo(21).TabIndex = 21
    Campo(8).TabIndex = 22
    Campo(59).TabIndex = 23
    Campo(22).TabIndex = 24
    Campo(9).TabIndex = 25
    Campo(60).TabIndex = 26
    Campo(10).TabIndex = 27
    Campo(61).TabIndex = 28
    Campo(11).TabIndex = 29
    Campo(62).TabIndex = 30
    Campo(12).TabIndex = 31
    Campo(63).TabIndex = 32
    Campo(13).TabIndex = 33
    Campo(64).TabIndex = 34
    Campo(14).TabIndex = 35
    Campo(65).TabIndex = 36
    '----- Categoría BRILLANTES
    Campo(23).TabIndex = 37
    Campo(24).TabIndex = 38
    Campo(25).TabIndex = 39
    Campo(26).TabIndex = 40
    Campo(27).TabIndex = 41
    Campo(28).TabIndex = 42
    Campo(29).TabIndex = 43
    Campo(30).TabIndex = 44
    Campo(31).TabIndex = 45
    Campo(32).TabIndex = 46
    Campo(33).TabIndex = 47
    Campo(34).TabIndex = 48
    Campo(35).TabIndex = 49
    '----- Categoría RELOJES FINOS
    Campo(36).TabIndex = 50
    Campo(37).TabIndex = 51
    Campo(38).TabIndex = 52
    Campo(39).TabIndex = 53
    Campo(40).TabIndex = 54
    Campo(41).TabIndex = 55
    '----- Categoría AUTOS / MOTOS
    Campo(42).TabIndex = 56
    Campo(43).TabIndex = 57
    Campo(44).TabIndex = 58
    Campo(45).TabIndex = 59
    Campo(46).TabIndex = 60
    Campo(47).TabIndex = 61
    Campo(48).TabIndex = 63
    '----- Categoría APARATOS ELECTRONICOS
    TipoAparatos.TabIndex = 64
    Campo(52).TabIndex = 65
    Campo(89).TabIndex = 66
    Campo(90).TabIndex = 67
    Campo(51).TabIndex = 68
    Campo(91).TabIndex = 69
    '----- Categoría VARIOS
    Campo(53).TabIndex = 70
    '----- Categoría PLATA
    Campo(66).TabIndex = 71
    Campo(72).TabIndex = 72
    Campo(78).TabIndex = 73
    Campo(83).TabIndex = 74
    Campo(67).TabIndex = 75
    Campo(73).TabIndex = 76
    Campo(79).TabIndex = 77
    Campo(84).TabIndex = 78
    Campo(68).TabIndex = 79
    Campo(74).TabIndex = 80
    Campo(80).TabIndex = 81
    Campo(85).TabIndex = 82
    Campo(69).TabIndex = 83
    Campo(75).TabIndex = 84
    Campo(81).TabIndex = 85
    Campo(86).TabIndex = 86
    Campo(70).TabIndex = 87
    Campo(76).TabIndex = 88
    Campo(82).TabIndex = 89
    Campo(87).TabIndex = 90
    Campo(71).TabIndex = 91
    Campo(77).TabIndex = 92
    Campo(88).TabIndex = 93
    '----- Resto de los Campos
    Vencimiento(0).TabIndex = 94
    Promocion.TabIndex = 95
    Campo(16).TabIndex = 96
End Function
Private Sub HabilitaCategoria()
    '----- Habilito Frames de Categorias
    Select Case Val(Left(Categoria.Text, 2))
           Case Is = 1
                '------ ORO
                FBrillantes.Visible = False
                FRelojes.Visible = False
                FAutos.Visible = False
                FAparatos.Visible = False
                FVarios.Visible = False
                FPlata.Visible = False
                FBrillantes.Enabled = False
                FRelojes.Enabled = False
                FAutos.Enabled = False
                FAparatos.Enabled = False
                FVarios.Enabled = False
                FPlata.Enabled = False
                FOro.Enabled = True
                FOro.Left = 60
                FOro.Top = 3300
                FOro.width = 6075
                FOro.height = 6435
                FOro.Visible = True
                
           Case Is = 2
                '------ BRILLANTES
                FOro.Visible = False
                FRelojes.Visible = False
                FAutos.Visible = False
                FAparatos.Visible = False
                FVarios.Visible = False
                FPlata.Visible = False
                FOro.Enabled = False
                FRelojes.Enabled = False
                FAutos.Enabled = False
                FAparatos.Enabled = False
                FVarios.Enabled = False
                FPlata.Enabled = False
                FBrillantes.Enabled = True
                FBrillantes.Left = 60
                FBrillantes.Top = 3300
                FBrillantes.width = 6075
                FBrillantes.height = 6435
                FBrillantes.Visible = True
                
           Case Is = 3
                '------ RELOJES FINOS
                FOro.Visible = False
                FBrillantes.Visible = False
                FAutos.Visible = False
                FAparatos.Visible = False
                FVarios.Visible = False
                FPlata.Visible = False
                FOro.Enabled = False
                FBrillantes.Enabled = False
                FAutos.Enabled = False
                FAparatos.Enabled = False
                FVarios.Enabled = False
                FPlata.Enabled = False
                FRelojes.Enabled = True
                FRelojes.Left = 60
                FRelojes.Top = 3300
                FRelojes.width = 6075
                FRelojes.height = 6435
                FRelojes.Visible = True
                
           Case Is = 4
                '------ AUTOS / MOTOS
                FOro.Visible = False
                FBrillantes.Visible = False
                FRelojes.Visible = False
                FAparatos.Visible = False
                FVarios.Visible = False
                FPlata.Visible = False
                FOro.Enabled = False
                FBrillantes.Enabled = False
                FRelojes.Enabled = False
                FAparatos.Enabled = False
                FVarios.Enabled = False
                FPlata.Enabled = False
                FAutos.Enabled = True
                FAutos.Left = 60
                FAutos.Top = 3300
                FAutos.width = 6075
                FAutos.height = 6435
                FAutos.Visible = True
                
           Case Is = 5
                '------ APARATOS ELECTRONICOS
                FOro.Visible = False
                FBrillantes.Visible = False
                FRelojes.Visible = False
                FAutos.Visible = False
                FVarios.Visible = False
                FPlata.Visible = False
                FOro.Enabled = False
                FBrillantes.Enabled = False
                FRelojes.Enabled = False
                FAutos.Enabled = False
                FVarios.Enabled = False
                FAparatos.Enabled = True
                FPlata.Enabled = False
                FAparatos.Left = 60
                FAparatos.Top = 3300
                FAparatos.width = 6075
                FAparatos.height = 6435
                FAparatos.Visible = True
                
           Case Is = 6
                '------ VARIOS
                FOro.Visible = False
                FBrillantes.Visible = False
                FRelojes.Visible = False
                FAutos.Visible = False
                FAparatos.Visible = False
                FPlata.Visible = False
                FOro.Enabled = False
                FBrillantes.Enabled = False
                FRelojes.Enabled = False
                FAutos.Enabled = False
                FAparatos.Enabled = False
                FPlata.Enabled = False
                FVarios.Enabled = True
                FVarios.Left = 60
                FVarios.Top = 3300
                FVarios.width = 6075
                FVarios.height = 6435
                FVarios.Visible = True
    
           Case Is = 7
                '------ PALTA
                FOro.Visible = False
                FBrillantes.Visible = False
                FRelojes.Visible = False
                FAutos.Visible = False
                FAparatos.Visible = False
                FVarios.Visible = False
                FOro.Enabled = False
                FBrillantes.Enabled = False
                FRelojes.Enabled = False
                FAutos.Enabled = False
                FAparatos.Enabled = False
                FVarios.Enabled = False
                FPlata.Enabled = True
                FPlata.Left = 60
                FPlata.Top = 3300
                FPlata.width = 6075
                FPlata.height = 6435
                FPlata.Visible = True
    End Select
End Sub
Private Sub Vencimiento_Click(Index As Integer)
    If Index = 0 Then
       '----- Obtengo Días de la Promoción
       PromocionPASO = DameDiasPromocion(Trim(Promocion.Text))
       InteresDescuentoPASO = DameInteresPromocion(Trim(Promocion.Text))
       CambioComisionPASO = DameCambioInteresPromocion(Trim(Promocion.Text))
       '----- Calculo Próximo Vencimiento
       If Val(Left(Vencimiento(0).Text, 2)) <> 1 Then
          VFechaVencimiento = DameFechaVencimientoTradicional(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")) + PromocionPASO, Val(Left(Vencimiento(0).Text, 2)), VFestivo)
       Else
          VFechaVencimiento = CDate(FechaSISTEMA)
       End If
       TFechaVencimiento.Caption = Format(VFechaVencimiento, "dd-mmm-yyyy")
       '----- Obtengo Días Reales de Vencimiento
       VDiasCambio = CDate(TFechaVencimiento.Caption) - CDate(FechaSISTEMA)
       '----- Calculo Días Reales
       VDias.Caption = VDiasCambio & " Días"
       '----- Defino Comisión según Días de Vencimiento
       DeterminaComision
       '----- Despliego Comisión
       Comision.Caption = Format(VComision, "##0.00")
       '----- Calculo Pagos
       CalculaPagos
       DoEvents
    End If
End Sub
Private Sub Vencimiento_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Vencimiento_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub DeterminaComision()
    '----- Defino Comisión según Días de Vencimiento
    Select Case Val(Left(Vencimiento(0).Text, 2))
           Case Is = 30
                VComision = IIf(InteresDescuentoPASO = 0, VComisionOriginal, Round(VComisionOriginal - (VComisionOriginal * (InteresDescuentoPASO / 100)), 0))
           Case Is = 15
                VComision = Val(Format(VComisionOriginal / 2, "0000.00"))
           Case Is = 7
                VComision = Val(Format(VComisionOriginal / 4, "0000.00"))
           Case Is = 1
                VComision = 0.33
    End Select
    '----- Verifico Cambio de Comisión por Promoción
    If CambioComisionPASO <> 0 Then
       VComision = Format(CambioComisionPASO, "##0.00")
    End If
End Sub
Private Sub VerificaBoletinado_Click()
    '----- Valido Cliente Boletinado
    If Vacio(Campo(0).Text) = "N" Then
       VCB = EsClienteBoletinado(Campo(0).Text)
       If Left(VCB, 1) = "S" Then
          Mensaje "CLIENTE BOLETINADO" & Salto & Trim(Mid(VCB, 2, 120))
       Else
          Mensaje "CLIENTE NO BOLETINADO" & Salto & Trim(Mid(VCB, 2, 120))
       End If
    Else
       Campo(0).SetFocus
    End If
End Sub
Private Sub ImprimeTicketAparato(F As Long)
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
    Printer.Print " " + AjustaIzq(TipoAparatos.Text, 16)
    Printer.Print " " + AjustaIzq(Campo(52).Text, 16)
    Printer.Print " " + AjustaIzq(Campo(89).Text, 16)
    Printer.Print " " + AjustaIzq(Campo(90).Text, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + Cliente.Caption
    Printer.Print " " + AjustaIzq(Campo(0).Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " " + Mid(Campo(91).Text, 1, 30)
    If Val(Len(Mid(Campo(91).Text, 31, 30))) <> 0 Then
       Printer.Print " " + Mid(Campo(91).Text, 31, 30)
    End If
    If Val(Len(Mid(Campo(91).Text, 61, 30))) <> 0 Then
       Printer.Print " " + Mid(Campo(91).Text, 61, 30)
    End If
    If Val(Len(Mid(Campo(91).Text, 91, 30))) <> 0 Then
       Printer.Print " " + Mid(Campo(91).Text, 91, 30)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(Total.Caption, 13)
    Printer.Print " "
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
    Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
    Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
    Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
    Printer.FontSize = 10
    Printer.FontBold = False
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
Private Sub ImprimeTicketCompraOroPlata(F As Long, C As Integer)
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
    Printer.Print AjustaCentro("====================", 20)
    Printer.Print AjustaCentro("MOVIMIENTO", 20)
    Printer.Print AjustaCentro("====================", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 15
    Printer.Print AjustaCentro("B O L E T A", 20)
    Printer.Print AjustaCentro(Trim(Str(F)), 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + Cliente.Caption
    Printer.Print " " + AjustaIzq(Campo(0).Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Descripción: "
    If C = 1 Then
       VDescripcion = DameDescripcionBoletaCompraOro(NoSucursalGLOBAL, F)
    Else
       VDescripcion = DameDescripcionBoletaCompraPlata(NoSucursalGLOBAL, F)
    End If
    Printer.Print " " + VDescripcion
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 13: Printer.FontBold = True
    Printer.Print AjustaCentro("Total: " + Trim(Campo(16).Text), 22)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print
    Printer.Print
    Printer.Print
    Printer.Print "______________________________"
    Printer.Print AjustaCentro("F I R M A", 30)
    Printer.Print " "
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
Private Sub ImprimeTicketCompraAparato(F As Long)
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
    Printer.Print "===================="
    Printer.Print " " + AjustaCentro("MOVIMIENTO", 20)
    Printer.Print "===================="
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 15
    Printer.Print AjustaCentro("B O L E T A", 20)
    Printer.Print AjustaCentro(Trim(Str(F)), 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + Cliente.Caption
    Printer.Print " " + AjustaIzq(Campo(0).Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Descripción: "
    VDescripcion = DameDescripcionBoletaCompraAparato(NoSucursalGLOBAL, F)
    Printer.Print " " + Trim(Mid(VDescripcion, 1, 28))
    If Vacio(Mid(VDescripcion, 29, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 29, 28))
    End If
    If Vacio(Mid(VDescripcion, 57, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 57, 28))
    End If
    If Vacio(Mid(VDescripcion, 85, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 85, 28))
    End If
    If Vacio(Mid(VDescripcion, 113, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 113, 28))
    End If
    If Vacio(Mid(VDescripcion, 141, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 141, 28))
    End If
    If Vacio(Mid(VDescripcion, 169, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 169, 28))
    End If
    If Vacio(Mid(VDescripcion, 197, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 197, 28))
    End If
    If Vacio(Mid(VDescripcion, 225, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 225, 28))
    End If
    If Vacio(Mid(VDescripcion, 253, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 253, 28))
    End If
    If Vacio(Mid(VDescripcion, 281, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 281, 28))
    End If
    If Vacio(Mid(VDescripcion, 309, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 309, 28))
    End If
    If Vacio(Mid(VDescripcion, 337, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 337, 28))
    End If
    If Vacio(Mid(VDescripcion, 365, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 365, 28))
    End If
    If Vacio(Mid(VDescripcion, 393, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 393, 28))
    End If
    If Vacio(Mid(VDescripcion, 421, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 421, 28))
    End If
    If Vacio(Mid(VDescripcion, 449, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 449, 28))
    End If
    If Vacio(Mid(VDescripcion, 477, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 477, 28))
    End If
    If Vacio(Mid(VDescripcion, 505, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 505, 28))
    End If
    If Vacio(Mid(VDescripcion, 533, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 533, 28))
    End If
    If Vacio(Mid(VDescripcion, 561, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 561, 28))
    End If
    If Vacio(Mid(VDescripcion, 589, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 589, 28))
    End If
    If Vacio(Mid(VDescripcion, 617, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 617, 28))
    End If
    If Vacio(Mid(VDescripcion, 645, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 645, 28))
    End If
    If Vacio(Mid(VDescripcion, 673, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 673, 28))
    End If
    If Vacio(Mid(VDescripcion, 701, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 701, 28))
    End If
    If Vacio(Mid(VDescripcion, 729, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 729, 28))
    End If
    If Vacio(Mid(VDescripcion, 757, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 757, 28))
    End If
    If Vacio(Mid(VDescripcion, 785, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 785, 28))
    End If
    If Vacio(Mid(VDescripcion, 813, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 813, 28))
    End If
    If Vacio(Mid(VDescripcion, 841, 28)) = "N" Then
       Printer.Print " " + Trim(Mid(VDescripcion, 841, 28))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 13: Printer.FontBold = True
    Printer.Print AjustaCentro("Total: " + Trim(Campo(16).Text), 22)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print
    Printer.Print
    Printer.Print
    Printer.Print "______________________________"
    Printer.Print AjustaCentro("F I R M A", 30)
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
Private Sub ImprimeTicketPagoFacil(F As Long, FV As String, P As Double, APF As String)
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
    Printer.Print " C L I E N T E: " + Cliente.Caption
    Printer.Print " " + AjustaIzq(Campo(0).Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " FECHA VENCIMIENTO: " & FV
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(Total.Caption, 13)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    If APF = "SI" Then
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
       Printer.Print AjustaCentro("=== PAGO FACIL EXPRESS ===", 30)
       Printer.Print ""
       Printer.Print AjustaCentro(" 1: " + Format(CDate(FechaSISTEMA) + 15, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres01, "$###,##0.00"), 11), 30)
       Printer.Print AjustaCentro(" 2: " + Format(CDate(FechaSISTEMA) + 21, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres02, "$###,##0.00"), 11), 30)
       Printer.Print AjustaCentro(" 3: " + Format(CDate(FechaSISTEMA) + 30, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres03, "$###,##0.00"), 11), 30)
    End If
    If Val(Left(Categoria.Text, 2)) = 5 Then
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
Private Sub DespliegaCotizacionORO()
    '----- Despliego la Cotización de Oro
    Campo(49).Text = Format(VOro(2, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(50).Text = Format(VOro(3, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(54).Text = Format(VOro(4, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(55).Text = Format(VOro(5, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(56).Text = Format(VOro(6, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(58).Text = Format(VOro(7, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(59).Text = Format(VOro(8, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(60).Text = Format(VOro(9, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(61).Text = Format(VOro(10, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(62).Text = Format(VOro(11, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(63).Text = Format(VOro(12, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(64).Text = Format(VOro(13, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
    Campo(65).Text = Format(VOro(14, Val(Left(Cotizacion.Text, 1))), "#,##0.00")
End Sub
Function CalculaPrestamoOro() As Double
    '----- Calculo el Monto del Préstamo en caso de ser ORO
    CalculaPrestamoOro = (Val(Format(Campo(2).Text, "0000000000.00")) * Val(Format(Campo(49).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(3).Text, "0000000000.00")) * Val(Format(Campo(50).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(4).Text, "0000000000.00")) * Val(Format(Campo(54).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(5).Text, "0000000000.00")) * Val(Format(Campo(55).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(6).Text, "0000000000.00")) * Val(Format(Campo(56).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(7).Text, "0000000000.00")) * Val(Format(Campo(58).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(8).Text, "0000000000.00")) * Val(Format(Campo(59).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(9).Text, "0000000000.00")) * Val(Format(Campo(60).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(10).Text, "0000000000.00")) * Val(Format(Campo(61).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(11).Text, "0000000000.00")) * Val(Format(Campo(62).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(12).Text, "0000000000.00")) * Val(Format(Campo(63).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(13).Text, "0000000000.00")) * Val(Format(Campo(64).Text, "0000000000.00"))) + _
                         (Val(Format(Campo(14).Text, "0000000000.00")) * Val(Format(Campo(65).Text, "0000000000.00")))
End Function
Private Sub DespliegaCotizacionPLATA()
    '----- Despliego la Cotización de PLATA
    Campo(72).Text = Format(VPlata(1), "#,##0.00")
    Campo(73).Text = Format(VPlata(2), "#,##0.00")
    Campo(74).Text = Format(VPlata(3), "#,##0.00")
    Campo(75).Text = Format(VPlata(4), "#,##0.00")
    Campo(76).Text = Format(VPlata(5), "#,##0.00")
    Campo(77).Text = Format(VPlata(6), "#,##0.00")
End Sub
Function CalculaPrestamoPlata() As Double
    '----- Calculo el Monto del Préstamo en caso de ser PLATA
    CalculaPrestamoPlata = (Val(Format(Campo(66).Text, "0000000000.00")) * Val(Format(Campo(72).Text, "0000000000.00"))) + _
                           (Val(Format(Campo(67).Text, "0000000000.00")) * Val(Format(Campo(73).Text, "0000000000.00"))) + _
                           (Val(Format(Campo(68).Text, "0000000000.00")) * Val(Format(Campo(74).Text, "0000000000.00"))) + _
                           (Val(Format(Campo(69).Text, "0000000000.00")) * Val(Format(Campo(75).Text, "0000000000.00"))) + _
                           (Val(Format(Campo(70).Text, "0000000000.00")) * Val(Format(Campo(76).Text, "0000000000.00"))) + _
                           (Val(Format(Campo(71).Text, "0000000000.00")) * Val(Format(Campo(77).Text, "0000000000.00")))
End Function




