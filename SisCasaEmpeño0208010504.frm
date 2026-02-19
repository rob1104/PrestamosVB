VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCorreccionesBoletas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Correcciones: Boletas"
   ClientHeight    =   9300
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10545
   Icon            =   "SisCasaEmpeño0208010504.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "SisCasaEmpeño0208010504.frx":030A
   ScaleHeight     =   9300
   ScaleWidth      =   10545
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   0
      TabIndex        =   176
      Top             =   3240
      Width           =   10515
      Begin VB.Label LTipoPrestamo 
         Alignment       =   1  'Right Justify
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
         Height          =   255
         Left            =   660
         TabIndex        =   177
         Top             =   240
         Width           =   9495
      End
   End
   Begin VB.Frame FPlata 
      Height          =   5235
      Left            =   60
      TabIndex        =   153
      Top             =   4020
      Visible         =   0   'False
      Width           =   6075
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   88
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   165
         Top             =   3120
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   87
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   164
         Top             =   2760
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   86
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   163
         Top             =   2400
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   85
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   162
         Top             =   2040
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   84
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   161
         Top             =   1680
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   83
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   160
         Top             =   1320
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   71
         Left            =   840
         TabIndex        =   159
         Top             =   3120
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   70
         Left            =   840
         TabIndex        =   158
         Top             =   2760
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   69
         Left            =   840
         TabIndex        =   157
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   68
         Left            =   840
         TabIndex        =   156
         Top             =   2040
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   67
         Left            =   840
         TabIndex        =   155
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   66
         Left            =   840
         TabIndex        =   154
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label21 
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
         TabIndex        =   175
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 999:"
         Height          =   195
         Index           =   19
         Left            =   120
         TabIndex        =   174
         Top             =   2820
         Width           =   1095
      End
      Begin VB.Label Label10 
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
         TabIndex        =   173
         Top             =   1080
         Width           =   2775
      End
      Begin VB.Label Ley 
         Caption         =   "Joyería:"
         Height          =   195
         Index           =   20
         Left            =   120
         TabIndex        =   172
         Top             =   3180
         Width           =   1035
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 925:"
         Height          =   195
         Index           =   22
         Left            =   120
         TabIndex        =   171
         Top             =   2460
         Width           =   1095
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 900:"
         Height          =   195
         Index           =   23
         Left            =   120
         TabIndex        =   170
         Top             =   2100
         Width           =   1215
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 720:"
         Height          =   195
         Index           =   24
         Left            =   120
         TabIndex        =   169
         Top             =   1740
         Width           =   1215
      End
      Begin VB.Label Ley 
         Caption         =   "Ley 500:"
         Height          =   195
         Index           =   25
         Left            =   120
         TabIndex        =   168
         Top             =   1380
         Width           =   1035
      End
      Begin VB.Label Label6 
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
         TabIndex        =   167
         Top             =   600
         Width           =   5835
      End
      Begin VB.Label DescripcionPlata 
         Alignment       =   2  'Center
         Caption         =   "D e s c r i p c i ó n"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   180
         TabIndex        =   166
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame FRelojes 
      Height          =   1035
      Left            =   2100
      TabIndex        =   112
      Top             =   9780
      Visible         =   0   'False
      Width           =   855
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   36
         Left            =   1140
         TabIndex        =   35
         Top             =   660
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   37
         Left            =   1140
         TabIndex        =   36
         Top             =   1020
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   38
         Left            =   1140
         TabIndex        =   37
         Top             =   1380
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   39
         Left            =   1140
         TabIndex        =   38
         Top             =   1740
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   40
         Left            =   1140
         TabIndex        =   39
         Top             =   2100
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Height          =   2655
         Index           =   41
         Left            =   1140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   41
         Top             =   2460
         Width           =   4815
      End
      Begin VB.Label Label71 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "R E L O J E S    F I N O S"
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
         TabIndex        =   119
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label70 
         Caption         =   "Oro:"
         Height          =   195
         Left            =   120
         TabIndex        =   118
         Top             =   720
         Width           =   1035
      End
      Begin VB.Label Label69 
         Caption         =   "Acero Oro:"
         Height          =   195
         Left            =   120
         TabIndex        =   117
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label68 
         Caption         =   "Acero:"
         Height          =   195
         Left            =   120
         TabIndex        =   116
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label67 
         Caption         =   "Piel:"
         Height          =   195
         Left            =   120
         TabIndex        =   115
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label Label65 
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   120
         TabIndex        =   114
         Top             =   2520
         Width           =   1395
      End
      Begin VB.Label Label55 
         Caption         =   "Otros:"
         Height          =   195
         Left            =   120
         TabIndex        =   113
         Top             =   2160
         Width           =   1095
      End
   End
   Begin VB.Frame FBrillantes 
      Height          =   975
      Left            =   1020
      TabIndex        =   102
      Top             =   9780
      Visible         =   0   'False
      Width           =   975
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   23
         Left            =   1140
         TabIndex        =   23
         Top             =   900
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   25
         Left            =   1140
         TabIndex        =   25
         Top             =   1260
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   27
         Left            =   1140
         TabIndex        =   27
         Top             =   1620
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   29
         Left            =   1140
         TabIndex        =   29
         Top             =   1980
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   31
         Left            =   1140
         TabIndex        =   31
         Top             =   2340
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   33
         Left            =   1140
         TabIndex        =   33
         Top             =   2700
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   24
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   24
         Top             =   900
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   26
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   26
         Top             =   1260
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   28
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   28
         Top             =   1620
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   30
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   30
         Top             =   1980
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   32
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   32
         Top             =   2340
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   34
         Left            =   1860
         ScrollBars      =   2  'Vertical
         TabIndex        =   34
         Top             =   2700
         Width           =   4095
      End
      Begin VB.TextBox Campo 
         Height          =   1695
         Index           =   35
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   40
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
         TabIndex        =   111
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label62 
         Caption         =   "Quilates:"
         Height          =   195
         Left            =   120
         TabIndex        =   110
         Top             =   2760
         Width           =   1035
      End
      Begin VB.Label Label61 
         Caption         =   "10 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   109
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label60 
         Caption         =   "14 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   108
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label59 
         Caption         =   "18 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   107
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label Label58 
         Caption         =   "Descripción Adicional:"
         Height          =   195
         Left            =   120
         TabIndex        =   106
         Top             =   3120
         Width           =   5835
      End
      Begin VB.Label Label57 
         Caption         =   "Platino:"
         Height          =   195
         Left            =   120
         TabIndex        =   105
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
         TabIndex        =   104
         Top             =   660
         Width           =   4095
      End
      Begin VB.Label Label54 
         Caption         =   "Plata Paladio:"
         Height          =   195
         Left            =   120
         TabIndex        =   103
         Top             =   2040
         Width           =   1095
      End
   End
   Begin VB.Frame FVarios 
      Height          =   975
      Left            =   120
      TabIndex        =   136
      Top             =   9780
      Visible         =   0   'False
      Width           =   795
      Begin VB.TextBox Campo 
         Height          =   4455
         Index           =   53
         Left            =   1140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   54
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
         TabIndex        =   138
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label91 
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   180
         TabIndex        =   137
         Top             =   720
         Width           =   1395
      End
   End
   Begin VB.Frame FAparatos 
      Height          =   915
      Left            =   4140
      TabIndex        =   129
      Top             =   9900
      Visible         =   0   'False
      Width           =   735
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   54
         Left            =   4380
         TabIndex        =   139
         Top             =   1740
         Width           =   1575
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   49
         Left            =   1320
         TabIndex        =   50
         Top             =   1020
         Width           =   4635
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   50
         Left            =   1320
         TabIndex        =   51
         Top             =   1380
         Width           =   4635
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   51
         Left            =   1320
         TabIndex        =   52
         Top             =   1740
         Width           =   2475
      End
      Begin VB.TextBox Campo 
         Height          =   2955
         Index           =   52
         Left            =   1320
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   53
         Top             =   2100
         Width           =   4635
      End
      Begin VB.ComboBox TipoAparatos 
         Height          =   315
         Left            =   1320
         TabIndex        =   49
         Top             =   660
         Width           =   4635
      End
      Begin VB.Label Label39 
         Caption         =   "Año:"
         Height          =   195
         Left            =   3960
         TabIndex        =   140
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
         TabIndex        =   135
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label85 
         Caption         =   "Marca:"
         Height          =   195
         Left            =   120
         TabIndex        =   134
         Top             =   1080
         Width           =   1275
      End
      Begin VB.Label Label84 
         Caption         =   "Modelo:"
         Height          =   195
         Left            =   120
         TabIndex        =   133
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label83 
         Caption         =   "No. Serie:"
         Height          =   195
         Left            =   120
         TabIndex        =   132
         Top             =   1800
         Width           =   1215
      End
      Begin VB.Label Label82 
         Caption         =   "Caracteristicas:"
         Height          =   195
         Left            =   120
         TabIndex        =   131
         Top             =   2160
         Width           =   1635
      End
      Begin VB.Label Label46 
         Caption         =   "Tipo Aparato:"
         Height          =   195
         Left            =   120
         TabIndex        =   130
         Top             =   720
         Width           =   2355
      End
   End
   Begin VB.Frame FAutos 
      Height          =   1095
      Left            =   3120
      TabIndex        =   120
      Top             =   9840
      Visible         =   0   'False
      Width           =   855
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   42
         Left            =   1140
         TabIndex        =   42
         Top             =   660
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   43
         Left            =   1140
         TabIndex        =   43
         Top             =   1020
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   44
         Left            =   1140
         TabIndex        =   44
         Top             =   1380
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   45
         Left            =   1140
         TabIndex        =   45
         Top             =   1740
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   46
         Left            =   1140
         TabIndex        =   46
         Top             =   2100
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   47
         Left            =   1140
         TabIndex        =   47
         Top             =   2460
         Width           =   4815
      End
      Begin VB.TextBox Campo 
         Height          =   2235
         Index           =   48
         Left            =   1140
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   48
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
         TabIndex        =   128
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label77 
         Caption         =   "Marca:"
         Height          =   195
         Left            =   120
         TabIndex        =   127
         Top             =   720
         Width           =   1035
      End
      Begin VB.Label Label76 
         Caption         =   "Tipo:"
         Height          =   195
         Left            =   120
         TabIndex        =   126
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label75 
         Caption         =   "Modelo:"
         Height          =   195
         Left            =   120
         TabIndex        =   125
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label74 
         Caption         =   "Placas:"
         Height          =   195
         Left            =   120
         TabIndex        =   124
         Top             =   1800
         Width           =   1095
      End
      Begin VB.Label Label73 
         Caption         =   "Observación:"
         Height          =   195
         Left            =   120
         TabIndex        =   123
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Label Label72 
         Caption         =   "Color:"
         Height          =   195
         Left            =   120
         TabIndex        =   122
         Top             =   2520
         Width           =   1215
      End
      Begin VB.Label Label64 
         Caption         =   "No. Serie:"
         Height          =   195
         Left            =   120
         TabIndex        =   121
         Top             =   2160
         Width           =   1095
      End
   End
   Begin VB.Frame FPrestamo 
      Height          =   5235
      Left            =   6180
      TabIndex        =   71
      Top             =   4020
      Width           =   4335
      Begin VB.Label Label43 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "V A L O R E S"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   9
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   120
         TabIndex        =   151
         Top             =   240
         Width           =   4095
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
         Left            =   1680
         TabIndex        =   149
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label LTipoPago 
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
         Left            =   1680
         TabIndex        =   148
         Top             =   1080
         Width           =   2535
      End
      Begin VB.Label LPlazo 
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
         Left            =   1680
         TabIndex        =   147
         Top             =   720
         Width           =   2535
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   144
         Top             =   1140
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   143
         Top             =   780
         Width           =   1875
      End
      Begin VB.Label LPagos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   315
         Left            =   1680
         TabIndex        =   141
         Top             =   1440
         Width           =   615
      End
      Begin VB.Label LUltimoPago 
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
         Left            =   1680
         TabIndex        =   83
         Top             =   3240
         Width           =   1575
      End
      Begin VB.Label LPagoFijo 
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
         Left            =   1680
         TabIndex        =   82
         Top             =   2880
         Width           =   1575
      End
      Begin VB.Label LValorComercial 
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
         Left            =   1680
         TabIndex        =   81
         Top             =   2160
         Width           =   1575
      End
      Begin VB.Label LInteres 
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
         Left            =   1680
         TabIndex        =   80
         Top             =   2520
         Width           =   1575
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
         Left            =   1680
         TabIndex        =   77
         Top             =   3600
         Width           =   1575
      End
      Begin VB.Label TTotal 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Left            =   180
         TabIndex        =   76
         Top             =   3660
         Width           =   1755
      End
      Begin VB.Label TPagoFijo 
         Caption         =   "Pago Fácil:"
         Height          =   195
         Left            =   180
         TabIndex        =   75
         Top             =   2940
         Width           =   1815
      End
      Begin VB.Label Label20 
         Caption         =   "% de Interes:"
         Height          =   195
         Left            =   180
         TabIndex        =   74
         Top             =   2580
         Width           =   1815
      End
      Begin VB.Label Label19 
         Caption         =   "Valor Comercial:"
         Height          =   195
         Left            =   180
         TabIndex        =   73
         Top             =   2220
         Width           =   1875
      End
      Begin VB.Label Label18 
         Caption         =   "Valor del Préstamo:"
         Height          =   195
         Left            =   180
         TabIndex        =   72
         Top             =   1860
         Width           =   2475
      End
      Begin VB.Label TUltimoPago 
         Caption         =   "Ultimo Pago:"
         Height          =   195
         Left            =   180
         TabIndex        =   84
         Top             =   3300
         Width           =   2175
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   142
         Top             =   1500
         Width           =   1875
      End
   End
   Begin VB.Frame FOro 
      Height          =   1215
      Left            =   9600
      TabIndex        =   63
      Top             =   9480
      Width           =   915
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   22
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   16
         Top             =   3480
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   21
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Top             =   3120
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   20
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   12
         Top             =   2760
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   19
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   10
         Top             =   2400
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   18
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   8
         Top             =   2040
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   17
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   1680
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   14
         Left            =   4920
         TabIndex        =   22
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   13
         Left            =   3960
         TabIndex        =   21
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   12
         Left            =   3000
         TabIndex        =   20
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   11
         Left            =   2040
         TabIndex        =   19
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   10
         Left            =   1080
         TabIndex        =   18
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   9
         Left            =   120
         TabIndex        =   17
         Top             =   4560
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   8
         Left            =   840
         TabIndex        =   15
         Top             =   3480
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   15
         Left            =   1620
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   1320
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   7
         Left            =   840
         TabIndex        =   13
         Top             =   3120
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   6
         Left            =   840
         TabIndex        =   11
         Top             =   2760
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   5
         Left            =   840
         TabIndex        =   9
         Top             =   2400
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   4
         Left            =   840
         TabIndex        =   7
         Top             =   2040
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   3
         Left            =   840
         TabIndex        =   5
         Top             =   1680
         Width           =   735
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   2
         Left            =   840
         TabIndex        =   3
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Descripcion 
         Alignment       =   2  'Center
         Caption         =   "Descripción"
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
         Height          =   255
         Left            =   4560
         TabIndex        =   152
         Top             =   240
         Width           =   1395
      End
      Begin VB.Label LCotizacion 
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
         Left            =   1560
         TabIndex        =   150
         Top             =   240
         Width           =   2835
      End
      Begin VB.Label Label38 
         Alignment       =   2  'Center
         Caption         =   "41.6 grs"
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
         Left            =   4920
         TabIndex        =   100
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label37 
         Alignment       =   2  'Center
         Caption         =   "8.3 grs"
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
         Left            =   3000
         TabIndex        =   99
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label36 
         Alignment       =   2  'Center
         Caption         =   "4.1 grs"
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
         Left            =   2040
         TabIndex        =   98
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label35 
         Alignment       =   2  'Center
         Caption         =   "2.1 grs"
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
         Left            =   1080
         TabIndex        =   97
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label34 
         Alignment       =   2  'Center
         Caption         =   "1.7 grs"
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
         Left            =   120
         TabIndex        =   96
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label33 
         Alignment       =   2  'Center
         Caption         =   "16.6 grs"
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
         Left            =   3960
         TabIndex        =   95
         Top             =   4920
         Width           =   915
      End
      Begin VB.Label Label25 
         Caption         =   "Cotización de Oro:"
         Height          =   195
         Left            =   120
         TabIndex        =   93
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
         TabIndex        =   92
         Top             =   3900
         Width           =   5775
      End
      Begin VB.Label Label30 
         Alignment       =   2  'Center
         Caption         =   "20 Pesos"
         Height          =   195
         Left            =   3960
         TabIndex        =   91
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         Caption         =   "2 Pesos"
         Height          =   195
         Left            =   120
         TabIndex        =   90
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Label28 
         Alignment       =   2  'Center
         Caption         =   "2½ Pesos"
         Height          =   195
         Left            =   1080
         TabIndex        =   89
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Label27 
         Alignment       =   2  'Center
         Caption         =   "5 Pesos"
         Height          =   195
         Left            =   2040
         TabIndex        =   88
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         Caption         =   "10 Pesos"
         Height          =   195
         Left            =   3000
         TabIndex        =   87
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         Caption         =   "50 Pesos"
         Height          =   195
         Left            =   4920
         TabIndex        =   86
         Top             =   4320
         Width           =   915
      End
      Begin VB.Label Label23 
         Caption         =   "21 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   85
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
         Left            =   1680
         TabIndex        =   70
         Top             =   1080
         Width           =   4275
      End
      Begin VB.Label Label16 
         Caption         =   "Oro Fino:"
         Height          =   195
         Left            =   120
         TabIndex        =   69
         Top             =   3180
         Width           =   1035
      End
      Begin VB.Label Label15 
         Caption         =   "Medalla:"
         Height          =   195
         Left            =   120
         TabIndex        =   68
         Top             =   3540
         Width           =   1155
      End
      Begin VB.Label Label14 
         Caption         =   "18 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   67
         Top             =   2460
         Width           =   1095
      End
      Begin VB.Label Label13 
         Caption         =   "14 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   66
         Top             =   2100
         Width           =   1215
      End
      Begin VB.Label Label12 
         Caption         =   "10 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   65
         Top             =   1740
         Width           =   1215
      End
      Begin VB.Label Label11 
         Caption         =   "8 K:"
         Height          =   195
         Left            =   120
         TabIndex        =   64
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
         TabIndex        =   94
         Top             =   660
         Width           =   5715
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   795
      Left            =   60
      TabIndex        =   60
      Top             =   900
      Width           =   10455
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   55
         Left            =   780
         TabIndex        =   146
         Top             =   300
         Width           =   1095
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
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   3540
         TabIndex        =   79
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de la Boleta:"
         Height          =   195
         Left            =   2100
         TabIndex        =   62
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Folio:"
         Height          =   195
         Left            =   240
         TabIndex        =   61
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Frame FCliente 
      Height          =   1455
      Left            =   60
      TabIndex        =   55
      Top             =   1740
      Width           =   10455
      Begin VB.ComboBox Categoria 
         Height          =   315
         Left            =   4620
         TabIndex        =   2
         Top             =   960
         Width           =   5715
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   1
         Left            =   1500
         TabIndex        =   1
         Top             =   960
         Width           =   2055
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   1500
         TabIndex        =   0
         Top             =   240
         Width           =   975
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
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   2580
         TabIndex        =   145
         Top             =   240
         Width           =   7755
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
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   1500
         TabIndex        =   101
         Top             =   600
         Width           =   8835
      End
      Begin VB.Label Label8 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   3720
         TabIndex        =   59
         Top             =   1020
         Width           =   1095
      End
      Begin VB.Label Label7 
         Caption         =   "Número de Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   58
         Top             =   1020
         Width           =   1455
      End
      Begin VB.Label Label4 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   57
         Top             =   660
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "Cliente:"
         Height          =   195
         Left            =   120
         TabIndex        =   56
         Top             =   300
         Width           =   1455
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   78
      Top             =   0
      Width           =   10545
      _ExtentX        =   18600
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
            Object.ToolTipText     =   "Confirmar Cambios de la Boleta"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "   F7 Limpiar Datos   "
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
      Left            =   6000
      Top             =   9720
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
            Picture         =   "SisCasaEmpeño0208010504.frx":064C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":0F26
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":1240
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":155A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":1874
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":1B8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":1EA8
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":21C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":24DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":2DB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":30D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":39AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":3CC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":4116
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010504.frx":49F0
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
Attribute VB_Name = "MBUtileriasCorreccionesBoletas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCorreccionesBoletas
'   ARCHIVO     : SisCasaEmpeño0208010504.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CORRECCIONES: BOLETAS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 28-JUL-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VCliente As Long
Dim VClienteIdentificacion As String
Dim VTipoPrestamo As String
Dim VFechaBoleta As String
Private Sub Campo_GotFocus(Index As Integer)
    If Index >= 2 And Index <= 8 Then
       '----- Inicializo Valores de Gramos ORO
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
    If Index >= 66 And Index <= 71 Then
       '----- Inicializo Valores de Gramos PLATA
       Campo(Index).Text = Format(Campo(Index).Text, "####0.00")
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
          '----- Valido que exista el Número de Cliente
          Set D0 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAECatalogoClientes WHERE NoCliente = " & Val(Campo(0).Text)
          D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D0, "") = True Then
             MensajeError "El Número del Cliente NO Existe"
             Campo(0).Text = VCliente
             Campo(0).SetFocus
             Exit Sub
          Else
             LCliente.Caption = IIf(IsNull(D0!NombreCliente), "", Trim(D0!NombreCliente))
             LIdentificacion.Caption = IIf(IsNull(D0!Identificacion), "", Trim(D0!Identificacion))
          End If
       End If
       If Index = 55 Then
          If Val(Campo(55).Text) <> 0 Then
             '----- Verifico si existe la Boleta
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                    "Folio = " & Val(Campo(55).Text)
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
                            Mensaje "La Boleta fue cambiada a Tradicional": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "EN"
                            Mensaje "La Boleta está Adjudicada": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                       Case Is = "LI"
                            Mensaje "La Boleta está Liquidada": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                       Case Is = "RE"
                            Mensaje "La Boleta está Refrendada": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                       Case Is = "AC"
                            Mensaje "La Boleta está Liquidada por Abono a Capital": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                       Case Is = "CA"
                            Mensaje "La Boleta está Cancelada": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                       Case Is = "CN"
                            Mensaje "La Boleta está Cancelada por Asignación de Nuevo Folio": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                       Case Is = "CI"
                            Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                       Case Is = "CV"
                            Mensaje "La Boleta está Cancelada Virtualmente": Campo(55).Text = "": Limpiar: Campo(55).SetFocus
                            Exit Sub
                End Select
                '----- Despliego Tipo de Prestamo
                If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
                Campo(0).Text = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                VCliente = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
                LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
                Campo(1).Text = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
                LCotizacion.Caption = IIf(IsNull(D1!TipoCotizacion), "", DameTipoCotizacion(D1!TipoCotizacion))
                LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
                Categoria.Text = IIf(IsNull(D1!NoCategoria), "", Format(D1!NoCategoria, "00") + ": " + DameNombreCategoria(D1!NoCategoria))
                LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
                LValorComercial.Caption = IIf(IsNull(D1!ValorComercial), "$0.00", Format(D1!ValorComercial, "$##,###,##0.00"))
                LInteres.Caption = IIf(IsNull(D1!PInteres), "0.00", Format(D1!PInteres, "##0.00"))
                If VTipoPrestamo = "PF" Then
                   LPlazo.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                   LTipoPago.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                   LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                   LPagoFijo.Caption = IIf(IsNull(D1!PagoFijo), "$0.00", Format(D1!PagoFijo, "$##,###,##0.00"))
                   LUltimoPago.Caption = IIf(IsNull(D1!UltimoPagoFijo), "$0.00", Format(D1!UltimoPagoFijo, "$##,###,##0.00"))
                   LTotal.Caption = Format(IIf(IsNull(D1!Prestamo), 0, D1!Prestamo) + IIf(IsNull(D1!Interes), 0, D1!Interes), "$##,###,##0.00")
                Else
                   LPlazo.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                   LTipoPago.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                   LPagos.Caption = 1
                   TPagoFijo.Caption = "Comisión:"
                   LPagoFijo.Caption = Format(IIf(IsNull(D1!Interes), 0, D1!Interes), "$##,###,##0.00")
                   TUltimoPago.Caption = "Total a Pagar:"
                   LUltimoPago.Caption = Format(IIf(IsNull(D1!Prestamo), 0, D1!Prestamo) + IIf(IsNull(D1!Interes), 0, D1!Interes), "$##,###,##0.00")
                   TTotal.Visible = False
                   LTotal.Visible = False
                End If
                VFechaBoleta = IIf(IsNull(D1!FechaBoleta), "", D1!FechaBoleta)
                '----- Valido Cierre Diario
                If ValidaCierre(VFechaBoleta) = "SI" Then
                   Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                   Limpiar
                   Campo(55).SetFocus
                   Exit Sub
                End If
                '----- Habilito Categoria
                HabilitaCategoria
                '----- Despliego Campos de Valores y Descripción
                Select Case Val(Left(Categoria.Text, 2))
                       Case Is = 1
                            '----- O R O
                            Campo(2).Text = IIf(IsNull(D1!Valor01), 0, Format(D1!Valor01, "##0.00"))
                            Campo(3).Text = IIf(IsNull(D1!Valor02), 0, Format(D1!Valor02, "##0.00"))
                            Campo(4).Text = IIf(IsNull(D1!Valor03), 0, Format(D1!Valor03, "##0.00"))
                            Campo(5).Text = IIf(IsNull(D1!Valor04), 0, Format(D1!Valor04, "##0.00"))
                            Campo(6).Text = IIf(IsNull(D1!Valor05), 0, Format(D1!Valor05, "##0.00"))
                            Campo(7).Text = IIf(IsNull(D1!Valor06), 0, Format(D1!Valor06, "##0.00"))
                            Campo(8).Text = IIf(IsNull(D1!Valor07), 0, Format(D1!Valor07, "##0.00"))
                            Campo(9).Text = IIf(IsNull(D1!Valor08), 0, Format(D1!Valor08, "###0"))
                            Campo(10).Text = IIf(IsNull(D1!Valor09), 0, Format(D1!Valor09, "###0"))
                            Campo(11).Text = IIf(IsNull(D1!Valor10), 0, Format(D1!Valor10, "###0"))
                            Campo(12).Text = IIf(IsNull(D1!Valor11), 0, Format(D1!Valor11, "###0"))
                            Campo(13).Text = IIf(IsNull(D1!Valor12), 0, Format(D1!Valor12, "###0"))
                            Campo(14).Text = IIf(IsNull(D1!Valor13), 0, Format(D1!Valor13, "###0"))
                            Campo(15).Text = IIf(IsNull(D1!Descripcion01), "", Trim(D1!Descripcion01))
                            Campo(17).Text = IIf(IsNull(D1!Descripcion02), "", Trim(D1!Descripcion02))
                            Campo(18).Text = IIf(IsNull(D1!Descripcion03), "", Trim(D1!Descripcion03))
                            Campo(19).Text = IIf(IsNull(D1!Descripcion04), "", Trim(D1!Descripcion04))
                            Campo(20).Text = IIf(IsNull(D1!Descripcion05), "", Trim(D1!Descripcion05))
                            Campo(21).Text = IIf(IsNull(D1!Descripcion06), "", Trim(D1!Descripcion06))
                            Campo(22).Text = IIf(IsNull(D1!Descripcion07), "", Trim(D1!Descripcion07))
                            DescripcionAdicionalGLOBAL = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
                            
                       Case Is = 2
                            '----- B R I L L A N T E S
                            Campo(23).Text = IIf(IsNull(D1!Valor01), 0, Format(D1!Valor01, "##0.00"))
                            Campo(25).Text = IIf(IsNull(D1!Valor02), 0, Format(D1!Valor02, "##0.00"))
                            Campo(27).Text = IIf(IsNull(D1!Valor03), 0, Format(D1!Valor03, "##0.00"))
                            Campo(29).Text = IIf(IsNull(D1!Valor04), 0, Format(D1!Valor04, "##0.00"))
                            Campo(31).Text = IIf(IsNull(D1!Valor05), 0, Format(D1!Valor05, "##0.00"))
                            Campo(33).Text = IIf(IsNull(D1!Valor06), 0, Format(D1!Valor06, "##0.00"))
                            Campo(24).Text = IIf(IsNull(D1!Descripcion01), "", Trim(D1!Descripcion01))
                            Campo(26).Text = IIf(IsNull(D1!Descripcion02), "", Trim(D1!Descripcion02))
                            Campo(28).Text = IIf(IsNull(D1!Descripcion03), "", Trim(D1!Descripcion03))
                            Campo(30).Text = IIf(IsNull(D1!Descripcion04), "", Trim(D1!Descripcion04))
                            Campo(32).Text = IIf(IsNull(D1!Descripcion05), "", Trim(D1!Descripcion05))
                            Campo(34).Text = IIf(IsNull(D1!Descripcion06), "", Trim(D1!Descripcion06))
                            Campo(35).Text = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
                
                       Case Is = 3
                            '----- R E L O J E S    F I N O S
                            Campo(36).Text = IIf(IsNull(D1!Valor01), 0, Format(D1!Valor01, "##0.00"))
                            Campo(37).Text = IIf(IsNull(D1!Valor02), 0, Format(D1!Valor02, "##0.00"))
                            Campo(38).Text = IIf(IsNull(D1!Valor03), 0, Format(D1!Valor03, "##0.00"))
                            Campo(39).Text = IIf(IsNull(D1!Valor04), 0, Format(D1!Valor04, "##0.00"))
                            Campo(40).Text = IIf(IsNull(D1!Valor05), 0, Format(D1!Valor05, "##0.00"))
                            Campo(41).Text = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
                
                       Case Is = 4
                            '----- A U T O S   /   M O T O S
                            Campo(42).Text = IIf(IsNull(D1!Descripcion01), "", Trim(D1!Descripcion01))
                            Campo(43).Text = IIf(IsNull(D1!Descripcion02), "", Trim(D1!Descripcion02))
                            Campo(44).Text = IIf(IsNull(D1!Descripcion03), "", Trim(D1!Descripcion03))
                            Campo(45).Text = IIf(IsNull(D1!Descripcion04), "", Trim(D1!Descripcion04))
                            Campo(46).Text = IIf(IsNull(D1!Descripcion05), "", Trim(D1!Descripcion05))
                            Campo(47).Text = IIf(IsNull(D1!Descripcion06), "", Trim(D1!Descripcion06))
                            Campo(48).Text = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
                
                       Case Is = 5
                            '----- A P A R A T O S    E L E C T R O N I C O S
                            TipoAparatos.Text = IIf(IsNull(D1!NoTipoAparato), "", Format(D1!NoTipoAparato, "00") + ": " + DameDescripcionTipoAparato(D1!NoTipoAparato))
                            Campo(49).Text = IIf(IsNull(D1!Descripcion01), "", Trim(D1!Descripcion01))
                            Campo(50).Text = IIf(IsNull(D1!Descripcion02), "", Trim(D1!Descripcion02))
                            Campo(51).Text = IIf(IsNull(D1!Descripcion03), "", Trim(D1!Descripcion03))
                            Campo(54).Text = IIf(IsNull(D1!Descripcion04), "", Trim(D1!Descripcion04))
                            Campo(52).Text = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
                
                       Case Is = 6
                            '----- V A R I O S
                            Campo(53).Text = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
                
                       Case Is = 7
                            '----- P L A T A
                            Campo(66).Text = IIf(IsNull(D1!Valor01), 0, Format(D1!Valor01, "##0.00"))
                            Campo(67).Text = IIf(IsNull(D1!Valor02), 0, Format(D1!Valor02, "##0.00"))
                            Campo(68).Text = IIf(IsNull(D1!Valor03), 0, Format(D1!Valor03, "##0.00"))
                            Campo(69).Text = IIf(IsNull(D1!Valor04), 0, Format(D1!Valor04, "##0.00"))
                            Campo(70).Text = IIf(IsNull(D1!Valor05), 0, Format(D1!Valor05, "##0.00"))
                            Campo(71).Text = IIf(IsNull(D1!Valor06), 0, Format(D1!Valor06, "##0.00"))
                            Campo(83).Text = IIf(IsNull(D1!Descripcion01), "", Trim(D1!Descripcion01))
                            Campo(84).Text = IIf(IsNull(D1!Descripcion02), "", Trim(D1!Descripcion02))
                            Campo(85).Text = IIf(IsNull(D1!Descripcion03), "", Trim(D1!Descripcion03))
                            Campo(86).Text = IIf(IsNull(D1!Descripcion04), "", Trim(D1!Descripcion04))
                            Campo(87).Text = IIf(IsNull(D1!Descripcion05), "", Trim(D1!Descripcion05))
                            Campo(88).Text = IIf(IsNull(D1!Descripcion06), "", Trim(D1!Descripcion06))
                            DescripcionAdicionalGLOBAL = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
                End Select
                '----- Desactivo Folio
                Campo(55).Enabled = False
                Campo(55).BackColor = WHITE
                Toolbar1.Buttons(1).Enabled = True
                Opciones(1).Enabled = True
                FCliente.Enabled = True
                Campo(0).SetFocus
                Exit Sub
             Else
                Limpiar
                MensajeError "El Número de la Boleta NO Existe": Campo(55).Text = "": Campo(55).SetFocus
                Exit Sub
             End If
          Else
              Campo(55).SetFocus
              Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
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
    If Index = 49 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 50 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 51 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 52 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 53 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 54 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 66 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 67 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 68 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 69 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 70 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 71 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 83 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 84 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 85 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 86 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 87 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 88 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index >= 2 And Index <= 8 Then
       '----- Formateo Gramos de ORO
       Campo(Index).Text = Format(Campo(Index).Text, "#,##0.00")
    End If
    If Index >= 9 And Index <= 14 Then
       '----- Formateo Monedas ORO
       Campo(Index).Text = Format(Campo(Index).Text, "##,##0")
    End If
    If Index = 23 Or Index = 25 Or Index = 27 Or Index = 29 Or Index = 31 Or Index = 33 Then
       '----- Formateo Gramos de BRILLANTES
       Campo(Index).Text = Format(Campo(Index).Text, "#,##0.00")
    End If
    If Index >= 36 And Index <= 40 Then
       '----- Formateo Gramos de RELOJES FINOS
       Campo(Index).Text = Format(Campo(Index).Text, "#,##0.00")
    End If
    If Index >= 66 And Index <= 71 Then
       '----- Formateo Gramos de PLATA
       Campo(Index).Text = Format(Campo(Index).Text, "#,##0.00")
    End If
End Sub
Private Sub Categoria_Click()
    '----- Habilito Categoria
    HabilitaCategoria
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
Private Sub Descripcion_Click()
    '----- Captura de Descripción Adicional de ORO
    If Val(Left(Categoria.Text, 2)) = 1 Then
       MBCapturaDescripcionAdicional.Show 1
       DoEvents
       Campo(2).SetFocus
    End If
End Sub
Private Sub DescripcionPlata_Click()
    '----- Captura de Descripción Adicional de PLATA
    If Val(Left(Categoria.Text, 2)) = 7 Then
       MBCapturaDescripcionAdicional.Show 1
       DoEvents
       Campo(66).SetFocus
    End If
End Sub
Private Sub Form_Load()
    '----- Defino TabIndex de Cada Campo
    DefinoTabIndex
    '----- Cargo Tipos de Aparatos
    CargoTiposAparatos
    '----- Cargo Categorías de Préstamo
    CargoCategorias
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 6
    Campo(1).MaxLength = 8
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
    Campo(49).MaxLength = 60
    Campo(50).MaxLength = 60
    Campo(51).MaxLength = 60
    Campo(52).MaxLength = 256
    Campo(53).MaxLength = 256
    Campo(54).MaxLength = 60
    Campo(55).MaxLength = 8
    Campo(66).MaxLength = 7
    Campo(83).MaxLength = 60
    Campo(67).MaxLength = 7
    Campo(84).MaxLength = 60
    Campo(68).MaxLength = 7
    Campo(85).MaxLength = 60
    Campo(69).MaxLength = 7
    Campo(86).MaxLength = 60
    Campo(70).MaxLength = 7
    Campo(87).MaxLength = 60
    Campo(71).MaxLength = 7
    Campo(88).MaxLength = 60
    '----- Inicializo Valores
    Limpiar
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
                            If Len(Trim(Campo(49).Text)) = 0 Then
                               MensajeError "La Captura de la Marca del Aparato es OBLIGATORIA"
                               Campo(49).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(50).Text)) = 0 Then
                               MensajeError "La Captura del Modelo del Aparato es OBLIGATORIA"
                               Campo(50).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(51).Text)) = 0 Then
                               MensajeError "La Captura del Número de Serie del Aparato es OBLIGATORIA"
                               Campo(51).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(54).Text)) = 0 Then
                               MensajeError "La Captura del Año del Aparato es OBLIGATORIA"
                               Campo(54).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(52).Text)) = 0 Then
                               MensajeError "La Captura de las Caracteristicas del Aparato es OBLIGATORIA"
                               Campo(52).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(49).Text)) = 0 And Len(Trim(Campo(50).Text)) = 0 And Len(Trim(Campo(51).Text)) = 0 And Len(Trim(Campo(54).Text)) = 0 And Len(Trim(Campo(52).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción es OBLIGATORIA"
                               Campo(49).SetFocus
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
                               MensajeError "La Captura de la Descripción de Ley 500 es OBLIGATORIA"
                               Campo(66).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(67).Text) <> 0 And Len(Trim(Campo(84).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Ley 720 es OBLIGATORIA"
                               Campo(67).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(68).Text) <> 0 And Len(Trim(Campo(85).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Ley 900 es OBLIGATORIA"
                               Campo(68).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(69).Text) <> 0 And Len(Trim(Campo(86).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Ley 925 es OBLIGATORIA"
                               Campo(69).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(70).Text) <> 0 And Len(Trim(Campo(87).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Ley 999 es OBLIGATORIA"
                               Campo(70).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(71).Text) <> 0 And Len(Trim(Campo(88).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción de Joyería 925 es OBLIGATORIA"
                               Campo(71).SetFocus
                               Exit Sub
                            End If
                            If Val(Campo(66).Text) = 0 And Val(Campo(67).Text) = 0 And Val(Campo(68).Text) = 0 And Val(Campo(69).Text) = 0 And Val(Campo(70).Text) = 0 And Val(Campo(71).Text) = 0 Then
                               MensajeError "La Captura de Gramos es OBLIGATORIA, de al menos un tipo de Ley"
                               Campo(66).SetFocus
                               Exit Sub
                            End If
                            If Len(Trim(Campo(83).Text)) = 0 And Len(Trim(Campo(84).Text)) = 0 And Len(Trim(Campo(85).Text)) = 0 And Len(Trim(Campo(86).Text)) = 0 And Len(Trim(Campo(87).Text)) = 0 And Len(Trim(Campo(88).Text)) = 0 Then
                               MensajeError "La Captura de la Descripción es OBLIGATORIA, de al menos un tipo de Ley"
                               Campo(83).SetFocus
                               Exit Sub
                            End If
                End Select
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
                If Len(Trim(Campo(49).Text)) = 0 Then Campo(49).Text = " "
                If Len(Trim(Campo(50).Text)) = 0 Then Campo(50).Text = " "
                If Len(Trim(Campo(51).Text)) = 0 Then Campo(51).Text = " "
                If Len(Trim(Campo(52).Text)) = 0 Then Campo(52).Text = " "
                If Len(Trim(Campo(53).Text)) = 0 Then Campo(53).Text = " "
                If Len(Trim(Campo(54).Text)) = 0 Then Campo(54).Text = " "
                If Len(Trim(Campo(66).Text)) = 0 Then Campo(66).Text = " "
                If Len(Trim(Campo(67).Text)) = 0 Then Campo(67).Text = " "
                If Len(Trim(Campo(68).Text)) = 0 Then Campo(68).Text = " "
                If Len(Trim(Campo(69).Text)) = 0 Then Campo(69).Text = " "
                If Len(Trim(Campo(70).Text)) = 0 Then Campo(70).Text = " "
                If Len(Trim(Campo(71).Text)) = 0 Then Campo(71).Text = " "
                If Len(Trim(Campo(83).Text)) = 0 Then Campo(83).Text = " "
                If Len(Trim(Campo(84).Text)) = 0 Then Campo(84).Text = " "
                If Len(Trim(Campo(85).Text)) = 0 Then Campo(85).Text = " "
                If Len(Trim(Campo(86).Text)) = 0 Then Campo(86).Text = " "
                If Len(Trim(Campo(87).Text)) = 0 Then Campo(87).Text = " "
                If Len(Trim(Campo(88).Text)) = 0 Then Campo(88).Text = " "
                '----- Confirmar Datos de Boleta
                If Siono("Están los Datos Correctos ?") = True Then
                   Screen.MousePointer = 11
                   '----- Limpio Descripción Anterior
                   Sql = "UPDATE SICAEBoletas SET NoTipoAparato = 0, Valor01 = 0, Valor02 = 0, Valor03 = 0, Valor04 = 0, Valor05 = 0, Valor06 = 0, Valor07 = 0, " & _
                                                 "Valor08 = 0, Valor09 = 0, Valor10 = 0, Valor11 = 0, Valor12 = 0, Valor13 = 0, Descripcion01 = ' ', Descripcion02 = ' ', Descripcion03 = ' ', Descripcion04 = ' ', " & _
                                                 "Descripcion05 = ' ', Descripcion06 = ' ', Descripcion07 = ' ', Descripcion08 = ' ' " & _
                                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                       "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                       "TipoPrestamo = '" & VTipoPrestamo & "'"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Boleta
                   Select Case Val(Left(Categoria.Text, 2))
                          Case Is = 1
                               '----- O R O
                               Sql = "UPDATE SICAEBoletas SET NoCategoria = " & Val(Left(Categoria.Text, 2)) & ", NoCliente = " & Val(Campo(0).Text) & ", " & _
                                                             "NoBolsa = " & Val(Campo(1).Text) & ", Valor01 = " & Val(Campo(2).Text) & ", " & _
                                                             "Valor02 = " & Val(Campo(3).Text) & ", Valor03 = " & Val(Campo(4).Text) & ", " & _
                                                             "Valor04 = " & Val(Campo(5).Text) & ", Valor05 = " & Val(Campo(6).Text) & ", " & _
                                                             "Valor06 = " & Val(Campo(7).Text) & ", Valor07 = " & Val(Campo(8).Text) & ", " & _
                                                             "Valor08 = " & Val(Campo(9).Text) & ", Valor09 = " & Val(Campo(10).Text) & ", " & _
                                                             "Valor10 = " & Val(Campo(11).Text) & ", Valor11 = " & Val(Campo(12).Text) & ", " & _
                                                             "Valor12 = " & Val(Campo(13).Text) & ", Valor13 = " & Val(Campo(14).Text) & ", " & _
                                                             "Descripcion01 = '" & Campo(15).Text & "', Descripcion02 = '" & Campo(17).Text & "', " & _
                                                             "Descripcion03 = '" & Campo(18).Text & "', Descripcion04 = '" & Campo(19).Text & "', " & _
                                                             "Descripcion05 = '" & Campo(20).Text & "', Descripcion06 = '" & Campo(21).Text & "', " & _
                                                             "Descripcion07 = '" & Campo(22).Text & "', Descripcion08 = '" & DescripcionAdicionalGLOBAL & "' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                          
                          Case Is = 2
                               '----- B R I L L A N T E S
                               Sql = "UPDATE SICAEBoletas SET NoCategoria = " & Val(Left(Categoria.Text, 2)) & ", NoCliente = " & Val(Campo(0).Text) & ", " & _
                                                             "NoBolsa = " & Val(Campo(1).Text) & ", Valor01 = " & Val(Campo(23).Text) & ", " & _
                                                             "Valor02 = " & Val(Campo(25).Text) & ", Valor03 = " & Val(Campo(27).Text) & ", " & _
                                                             "Valor04 = " & Val(Campo(29).Text) & ", Valor05 = " & Val(Campo(31).Text) & ", " & _
                                                             "Valor06 = " & Val(Campo(33).Text) & ", Descripcion01 = '" & Campo(24).Text & "', " & _
                                                             "Descripcion02 = '" & Campo(26).Text & "', Descripcion03 = '" & Campo(28).Text & "', " & _
                                                             "Descripcion04 = '" & Campo(30).Text & "', Descripcion05 = '" & Campo(32).Text & "', " & _
                                                             "Descripcion06 = '" & Campo(34).Text & "', Descripcion08 = '" & Campo(35).Text & "' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                   
                          Case Is = 3
                               '----- R E L O J E S    F I N O S
                               Sql = "UPDATE SICAEBoletas SET NoCategoria = " & Val(Left(Categoria.Text, 2)) & ", NoCliente = " & Val(Campo(0).Text) & ", " & _
                                                             "NoBolsa = " & Val(Campo(1).Text) & ", Valor01 = " & Val(Campo(36).Text) & ", " & _
                                                             "Valor02 = " & Val(Campo(37).Text) & ", Valor03 = " & Val(Campo(38).Text) & ", " & _
                                                             "Valor04 = " & Val(Campo(39).Text) & ", Valor05 = " & Val(Campo(40).Text) & ", " & _
                                                             "Descripcion08 = '" & Campo(41).Text & "' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                   
                          Case Is = 4
                               '----- A U T O S  /  M O T O S
                               Sql = "UPDATE SICAEBoletas SET NoCategoria = " & Val(Left(Categoria.Text, 2)) & ", NoCliente = " & Val(Campo(0).Text) & ", " & _
                                                             "NoBolsa = " & Val(Campo(1).Text) & ", Descripcion01 = '" & Campo(42).Text & "', " & _
                                                             "Descripcion02 = '" & Campo(43).Text & "', Descripcion03 = '" & Campo(44).Text & "', " & _
                                                             "Descripcion04 = '" & Campo(45).Text & "', Descripcion05 = '" & Campo(46).Text & "', " & _
                                                             "Descripcion06 = '" & Campo(47).Text & "', Descripcion08 = '" & Campo(48).Text & "' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                          
                          Case Is = 5
                               '----- A P A R A T O S    E L E C T R O N I C O S
                               Sql = "UPDATE SICAEBoletas SET NoCategoria = " & Val(Left(Categoria.Text, 2)) & ", NoCliente = " & Val(Campo(0).Text) & ", " & _
                                                             "NoBolsa = " & Val(Campo(1).Text) & ", Descripcion01 = '" & Campo(49).Text & "', " & _
                                                             "Descripcion02 = '" & Campo(50).Text & "', Descripcion03 = '" & Campo(51).Text & "', " & _
                                                             "Descripcion04 = '" & Campo(54).Text & "', Descripcion08 = '" & Campo(52).Text & "', " & _
                                                             "NoTipoAparato = " & Val(Left(TipoAparatos.Text, 2)) & " " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                   
                          Case Is = 6
                               '----- V A R I O S
                               Sql = "UPDATE SICAEBoletas SET NoCategoria = " & Val(Left(Categoria.Text, 2)) & ", NoCliente = " & Val(Campo(0).Text) & ", " & _
                                                             "NoBolsa = " & Val(Campo(1).Text) & ", Descripcion08 = '" & Campo(53).Text & "' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                   
                          Case Is = 7
                               '----- P L A T A
                               Sql = "UPDATE SICAEBoletas SET NoCategoria = " & Val(Left(Categoria.Text, 2)) & ", NoCliente = " & Val(Campo(0).Text) & ", " & _
                                                             "NoBolsa = " & Val(Campo(1).Text) & ", Valor01 = " & Val(Campo(66).Text) & ", " & _
                                                             "Valor02 = " & Val(Campo(67).Text) & ", Valor03 = " & Val(Campo(68).Text) & ", " & _
                                                             "Valor04 = " & Val(Campo(69).Text) & ", Valor05 = " & Val(Campo(70).Text) & ", " & _
                                                             "Valor06 = " & Val(Campo(71).Text) & ", Descripcion01 = '" & Campo(83).Text & "', " & _
                                                             "Descripcion02 = '" & Campo(84).Text & "', Descripcion03 = '" & Campo(85).Text & "', " & _
                                                             "Descripcion04 = '" & Campo(86).Text & "', Descripcion05 = '" & Campo(87).Text & "', " & _
                                                             "Descripcion06 = '" & Campo(88).Text & "', Descripcion08 = '" & DescripcionAdicionalGLOBAL & "' " & _
                                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(55).Text) & " AND " & _
                                                                   "TipoPrestamo = '" & VTipoPrestamo & "'"
                               SCONEXION.Execute (Sql)
                   End Select
                   Toolbar1.Buttons(1).Enabled = False
                   Opciones(1).Enabled = False
                   Campo(55).Enabled = True
                   Campo(55).BackColor = YELLOW
                   Screen.MousePointer = 0
                   Campo(55).SetFocus
                Else
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Inicializo Valores
                Limpiar
                Campo(55).SetFocus
                
           Case Is = 2
                '------ Inicializo Valores
                Limpiar
                Campo(55).Enabled = True
                Campo(55).SetFocus
                
           Case Is = 3
                '------ Salir de la Opcion
                Unload Me
    End Select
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
           Case Is = 1  '----- Correcciones de Boletas
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Inicializo Valores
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
    Campo(49).Text = ""
    Campo(50).Text = ""
    Campo(51).Text = ""
    Campo(52).Text = ""
    Campo(53).Text = ""
    Campo(54).Text = ""
    Campo(55).Text = ""
    Campo(66).Text = ""
    Campo(67).Text = ""
    Campo(68).Text = ""
    Campo(69).Text = ""
    Campo(70).Text = ""
    Campo(71).Text = ""
    Campo(83).Text = ""
    Campo(84).Text = ""
    Campo(85).Text = ""
    Campo(86).Text = ""
    Campo(87).Text = ""
    Campo(88).Text = ""
    LValorComercial.Caption = ""
    LInteres.Caption = ""
    LPagoFijo.Caption = ""
    LTotal.Caption = ""
    LUltimoPago.Caption = ""
    LCliente.Caption = ""
    LPagos.Caption = ""
    LPlazo.Caption = ""
    LTipoPago.Caption = ""
    LPrestamo.Caption = ""
    LIdentificacion.Caption = ""
    LCotizacion.Caption = ""
    LFechaBoleta.Caption = ""
    LTipoPrestamo.Caption = ""
    TPagoFijo.Caption = "Pago:"
    TUltimoPago.Caption = "Ultimo Pago:"
    LTotal.Visible = True
    TTotal.Visible = True
    '----- Establezco Controles
    FCliente.Enabled = False
    FOro.Enabled = False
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
    FPrestamo.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Opciones(1).Enabled = False
    FOro.Visible = True
    DoEvents
End Sub
Function DefinoTabIndex()
    '----- Defino el Tab Index de cada Campo
    Campo(55).TabIndex = 0
    Campo(0).TabIndex = 1
    Campo(1).TabIndex = 2
    '----- Categoría ORO
    Campo(2).TabIndex = 4
    Campo(15).TabIndex = 5
    Campo(3).TabIndex = 6
    Campo(17).TabIndex = 7
    Campo(4).TabIndex = 8
    Campo(18).TabIndex = 9
    Campo(5).TabIndex = 10
    Campo(19).TabIndex = 11
    Campo(6).TabIndex = 12
    Campo(20).TabIndex = 13
    Campo(7).TabIndex = 14
    Campo(21).TabIndex = 15
    Campo(8).TabIndex = 16
    Campo(22).TabIndex = 17
    Campo(9).TabIndex = 18
    Campo(10).TabIndex = 19
    Campo(11).TabIndex = 20
    Campo(12).TabIndex = 21
    Campo(13).TabIndex = 22
    Campo(14).TabIndex = 23
    '----- Categoría BRILLANTES
    Campo(23).TabIndex = 24
    Campo(24).TabIndex = 25
    Campo(25).TabIndex = 26
    Campo(26).TabIndex = 27
    Campo(27).TabIndex = 28
    Campo(28).TabIndex = 29
    Campo(29).TabIndex = 30
    Campo(30).TabIndex = 31
    Campo(31).TabIndex = 32
    Campo(32).TabIndex = 33
    Campo(33).TabIndex = 34
    Campo(34).TabIndex = 35
    Campo(35).TabIndex = 36
    '----- Categoría RELOJES FINOS
    Campo(36).TabIndex = 37
    Campo(37).TabIndex = 38
    Campo(38).TabIndex = 39
    Campo(39).TabIndex = 40
    Campo(40).TabIndex = 41
    Campo(41).TabIndex = 42
    '----- Categoría AUTOS / MOTOS
    Campo(42).TabIndex = 43
    Campo(43).TabIndex = 44
    Campo(44).TabIndex = 45
    Campo(45).TabIndex = 46
    Campo(46).TabIndex = 47
    Campo(47).TabIndex = 48
    Campo(48).TabIndex = 49
    '----- Categoría APARATOS ELECTRONICOS
    TipoAparatos.TabIndex = 50
    Campo(49).TabIndex = 51
    Campo(50).TabIndex = 52
    Campo(51).TabIndex = 53
    Campo(54).TabIndex = 54
    Campo(52).TabIndex = 55
    '----- Categoría VARIOS
    Campo(53).TabIndex = 56
    '----- Categoría PLATA
    Campo(66).TabIndex = 57
    Campo(83).TabIndex = 58
    Campo(67).TabIndex = 59
    Campo(84).TabIndex = 60
    Campo(68).TabIndex = 61
    Campo(85).TabIndex = 62
    Campo(69).TabIndex = 63
    Campo(86).TabIndex = 64
    Campo(70).TabIndex = 65
    Campo(87).TabIndex = 66
    Campo(71).TabIndex = 67
    Campo(88).TabIndex = 68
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
                FOro.Top = 4020
                FOro.width = 6075
                FOro.height = 5235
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
                FBrillantes.Top = 4020
                FBrillantes.width = 6075
                FBrillantes.height = 5235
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
                FRelojes.Top = 4020
                FRelojes.width = 6075
                FRelojes.height = 5235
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
                FAutos.Top = 4020
                FAutos.width = 6075
                FAutos.height = 5235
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
                FPlata.Enabled = False
                FAparatos.Enabled = True
                FAparatos.Left = 60
                FAparatos.Top = 4020
                FAparatos.width = 6075
                FAparatos.height = 5235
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
                FVarios.Top = 4020
                FVarios.width = 6075
                FVarios.height = 5235
                FVarios.Visible = True
    
           Case Is = 7
                '------ PLATA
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
                FPlata.Top = 4020
                FPlata.width = 6075
                FPlata.height = 5235
                FPlata.Visible = True
    End Select
End Sub
Private Sub CargoTiposAparatos()
    '----- Cargo Tipos de Aparatos
    Sql = "SELECT * FROM SICAECatalogoTiposAparatos ORDER BY NoTipoAparato"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Agrego Tipo de Aparato
             TipoAparatos.AddItem Format(D0!NoTipoAparato, "00") + ": " + Trim(D0!NombreTipoAparato)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       TipoAparatos.ListIndex = 0
    End If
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

