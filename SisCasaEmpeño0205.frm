VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBCapturaDolares 
   AutoRedraw      =   -1  'True
   BorderStyle     =   0  'None
   Caption         =   "    SICAE - BOLETAS - Opciones: Dólares"
   ClientHeight    =   7650
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12765
   Icon            =   "SisCasaEmpeño0205.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   NegotiateMenus  =   0   'False
   ScaleHeight     =   7650
   ScaleWidth      =   12765
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame DatosCaptura 
      Height          =   5235
      Left            =   60
      TabIndex        =   17
      Top             =   2400
      Width           =   12675
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   420
         Index           =   1
         Left            =   5940
         TabIndex        =   2
         Top             =   300
         Width           =   2475
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   7
         Left            =   2700
         TabIndex        =   8
         Top             =   4080
         Width           =   1395
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   6
         Left            =   2700
         TabIndex        =   7
         Top             =   3540
         Width           =   1395
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   5
         Left            =   2700
         TabIndex        =   6
         Top             =   3000
         Width           =   1395
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   4
         Left            =   2700
         TabIndex        =   5
         Top             =   2460
         Width           =   1395
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   3
         Left            =   2700
         TabIndex        =   4
         Top             =   1920
         Width           =   1395
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Index           =   2
         Left            =   2700
         TabIndex        =   3
         Top             =   1380
         Width           =   1395
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   420
         Index           =   0
         Left            =   1800
         TabIndex        =   1
         Top             =   300
         Width           =   2475
      End
      Begin VB.Label Pesos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   15.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   525
         Index           =   7
         Left            =   10680
         TabIndex        =   50
         Top             =   4260
         Width           =   1875
      End
      Begin VB.Label TotalBilletes 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   15.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   495
         Left            =   2700
         TabIndex        =   48
         Top             =   4620
         Width           =   1395
      End
      Begin VB.Label Label7 
         Caption         =   "PESOS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   8280
         TabIndex        =   47
         Top             =   2880
         Width           =   4275
      End
      Begin VB.Label Label5 
         Caption         =   "DOLARES"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   435
         Left            =   8280
         TabIndex        =   46
         Top             =   1440
         Width           =   4275
      End
      Begin VB.Label Label19 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "BILLETES"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   2700
         TabIndex        =   45
         Top             =   960
         Width           =   1395
      End
      Begin VB.Label Pesos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   26.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   870
         Index           =   6
         Left            =   8280
         TabIndex        =   44
         Top             =   3360
         Width           =   4275
      End
      Begin VB.Label Dolares 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   26.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   870
         Index           =   6
         Left            =   8280
         TabIndex        =   43
         Top             =   1920
         Width           =   4275
      End
      Begin VB.Label Pesos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   5
         Left            =   6240
         TabIndex        =   42
         Top             =   4080
         Width           =   1935
      End
      Begin VB.Label Dolares 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   5
         Left            =   4200
         TabIndex        =   41
         Top             =   4080
         Width           =   1935
      End
      Begin VB.Label Label17 
         Caption         =   "Billete 100 Dólares:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   40
         Top             =   4140
         Width           =   2475
      End
      Begin VB.Label Pesos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   4
         Left            =   6240
         TabIndex        =   39
         Top             =   3540
         Width           =   1935
      End
      Begin VB.Label Dolares 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   4
         Left            =   4200
         TabIndex        =   38
         Top             =   3540
         Width           =   1935
      End
      Begin VB.Label Label16 
         Caption         =   "Billete 50 Dólares:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   37
         Top             =   3600
         Width           =   2475
      End
      Begin VB.Label Pesos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   3
         Left            =   6240
         TabIndex        =   36
         Top             =   3000
         Width           =   1935
      End
      Begin VB.Label Dolares 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   3
         Left            =   4200
         TabIndex        =   35
         Top             =   3000
         Width           =   1935
      End
      Begin VB.Label Label15 
         Caption         =   "Billete 20 Dólares:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   34
         Top             =   3060
         Width           =   2475
      End
      Begin VB.Label Pesos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   2
         Left            =   6240
         TabIndex        =   33
         Top             =   2460
         Width           =   1935
      End
      Begin VB.Label Dolares 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   2
         Left            =   4200
         TabIndex        =   32
         Top             =   2460
         Width           =   1935
      End
      Begin VB.Label Label14 
         Caption         =   "Billete 10 Dólares:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   31
         Top             =   2520
         Width           =   2475
      End
      Begin VB.Label Pesos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   1
         Left            =   6240
         TabIndex        =   30
         Top             =   1920
         Width           =   1935
      End
      Begin VB.Label Dolares 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   1
         Left            =   4200
         TabIndex        =   29
         Top             =   1920
         Width           =   1935
      End
      Begin VB.Label Label13 
         Caption         =   "Billete 5 Dólares:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   28
         Top             =   1980
         Width           =   2475
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "PESOS"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   6240
         TabIndex        =   27
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "DOLARES"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   11.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   4200
         TabIndex        =   26
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label Pesos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   0
         Left            =   6240
         TabIndex        =   25
         Top             =   1380
         Width           =   1935
      End
      Begin VB.Label Dolares 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   450
         Index           =   0
         Left            =   4200
         TabIndex        =   24
         Top             =   1380
         Width           =   1935
      End
      Begin VB.Label Label10 
         Caption         =   "Billete 1 Dólar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   23
         Top             =   1440
         Width           =   2955
      End
      Begin VB.Label TituloPesos 
         Caption         =   "Cantidad de Pesos:"
         Height          =   195
         Left            =   4440
         TabIndex        =   22
         Top             =   420
         Width           =   2055
      End
      Begin VB.Label TituloDolares 
         Caption         =   "Cantidad de Dólares:"
         Height          =   195
         Left            =   180
         TabIndex        =   18
         Top             =   420
         Width           =   2055
      End
      Begin VB.Label Label18 
         Caption         =   "Total de Billetes:"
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
         Height          =   315
         Left            =   180
         TabIndex        =   49
         Top             =   4680
         Width           =   2955
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Cambio Promedio:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   8340
         TabIndex        =   51
         Top             =   4440
         Width           =   2835
      End
   End
   Begin VB.Frame DatosTipoCambio 
      Height          =   1455
      Left            =   60
      TabIndex        =   10
      Top             =   900
      Width           =   12675
      Begin VB.ComboBox TipoMovimiento 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   1740
         TabIndex        =   0
         Top             =   660
         Width           =   3795
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Venta"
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
         Height          =   225
         Left            =   8340
         TabIndex        =   52
         Top             =   660
         Width           =   1155
      End
      Begin VB.Label UnDolar 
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
         Left            =   9600
         TabIndex        =   21
         Top             =   300
         Width           =   1155
      End
      Begin VB.Label Venta 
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
         Left            =   8340
         TabIndex        =   20
         Top             =   300
         Width           =   1155
      End
      Begin VB.Label Compra 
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
         Left            =   7080
         TabIndex        =   19
         Top             =   300
         Width           =   1155
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Movimiento:"
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   180
         TabIndex        =   16
         Top             =   780
         Width           =   1875
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Compra"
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
         Height          =   240
         Left            =   7080
         TabIndex        =   15
         Top             =   660
         Width           =   1155
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Un Dólar"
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
         Height          =   225
         Left            =   9600
         TabIndex        =   14
         Top             =   660
         Width           =   1155
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Cambio:"
         ForeColor       =   &H80000008&
         Height          =   240
         Left            =   5760
         TabIndex        =   13
         Top             =   360
         Width           =   1875
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha Movimiento:"
         ForeColor       =   &H80000008&
         Height          =   225
         Left            =   180
         TabIndex        =   12
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label FechaMovimiento 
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
         TabIndex        =   11
         Top             =   300
         Width           =   3795
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   12765
      _ExtentX        =   22516
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      HelpContextID   =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Guarda Movimientos de Dólares"
            ImageIndex      =   20
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
                  Object.Visible         =   0   'False
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   21
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   22
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   8880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   22
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":5D0C
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":697C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":6C96
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":6FB0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":72CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":7BA4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":7EBE
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":8798
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":8AB2
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":8DCC
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":921E
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0205.frx":9AF8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Limpiar 
         Caption         =   "Limpiar Datos"
         Shortcut        =   {F7}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBCapturaDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaDolares
'   ARCHIVO     : SisCasaEmpeño0205.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE MOVIMIENTOS DE DOLARES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VLimiteCompra As Double
Dim VLimiteVenta As Double
Dim VLimiteTotal As Double
Dim VTipoCambioPromedio As Double
Dim VImporteRecibido As Double
Dim FolioSiguiente As Long
Dim TC(6, 2) As Double
Private Sub Campo_Change(Index As Integer)
    If Index >= 2 Then
       CalculaTotal
    End If
    If Val(StripString(Campo(0).Text)) <> 0 Then
       If Val(StripString(Dolares(6).Caption)) > Val(StripString(Campo(0).Text)) Then
          MensajeError "El Importe causado por los Billetes capturados es MAYOR a la Cantidad de Dólares"
          Campo(Index).Text = "0"
          Campo(Index).BackColor = YELLOW
          Campo(Index).SelStart = 0
          Campo(Index).SelLength = Len(Campo(Index).Text)
          Campo(Index).SetFocus
          Exit Sub
       End If
    End If
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 0 Or Index = 1 Then
       Campo(Index).Text = Format(Campo(Index).Text, "#######0.00")
    Else
       Campo(Index).Text = Format(Campo(Index).Text, "#######0")
    End If
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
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
          If Val(StripString(Campo(0).Text)) > VLimiteTotal Then
             MensajeError "El Importe de Dólares NO PUEDE ser MAYOR del Límite del Sistema: " & Format(VLimiteTotal, "$###,##0.00")
             Campo(0).BackColor = YELLOW
             Campo(0).SelStart = 0
             Campo(0).SelLength = Len(Campo(0).Text)
             Campo(0).SetFocus
             Exit Sub
          End If
          If TipoMovimiento.Text = "COMPRA" Then
             If Val(StripString(Campo(0).Text)) >= VLimiteCompra Then
                MensajeError "El Monto a COMPRAR es Mayor del Límite del Sistema: " & Format(VLimiteCompra, "$###,##0.00")
                Campo(0).BackColor = YELLOW
                Campo(0).SelStart = 0
                Campo(0).SelLength = Len(Campo(0).Text)
                Campo(0).SetFocus
                Exit Sub
             End If
          Else
             If Val(StripString(Campo(0).Text)) >= VLimiteVenta Then
                MensajeError "El Monto a VENDER es Mayor del Límite del Sistema: " & Format(VLimiteVenta, "$###,##0.00")
                Campo(0).BackColor = YELLOW
                Campo(0).SelStart = 0
                Campo(0).SelLength = Len(Campo(0).Text)
                Campo(0).SetFocus
                Exit Sub
             End If
          End If
          If TipoMovimiento.Text = "VENTA" Then
             If Val(StripString(Venta.Caption)) <> 0 Then
                If Val(StripString(Campo(0).Text)) <> 0 Then
                   Campo(1).Text = Format(RedondeaCentavos(Val(StripString(Campo(0).Text)) * Val(StripString(Venta.Caption))), "$###,##0.00")
                   Campo(2).SetFocus
                   Exit Sub
                End If
             End If
          End If
       End If
       If Index = 1 Then
          If TipoMovimiento.Text = "VENTA" Then
             If Val(StripString(Venta.Caption)) <> 0 Then
                If Val(StripString(Campo(1).Text)) <> 0 Then
                   Campo(0).Text = Format(Int(Val(StripString(Campo(1).Text)) / Val(StripString(Venta.Caption))), "###,##0.00")
                   If Val(StripString(Campo(0).Text)) > VLimiteTotal Then
                      MensajeError "El Importe de Dólares NO PUEDE ser MAYOR del Límite del Sistema: " & Format(VLimiteTotal, "$###,##0.00")
                      Campo(0).BackColor = YELLOW
                      Campo(0).SelStart = 0
                      Campo(0).SelLength = Len(Campo(0).Text)
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                   If TipoMovimiento.Text = "COMPRA" Then
                      If Val(StripString(Campo(0).Text)) >= VLimiteCompra Then
                         MensajeError "El Monto a COMPRAR es Mayor del Límite del Sistema: " & Format(VLimiteCompra, "$###,##0.00")
                         Campo(0).BackColor = YELLOW
                         Campo(0).SelStart = 0
                         Campo(0).SelLength = Len(Campo(0).Text)
                         Campo(0).SetFocus
                         Exit Sub
                      End If
                   Else
                      If Val(StripString(Campo(0).Text)) >= VLimiteVenta Then
                         MensajeError "El Monto a VENDER es Mayor del Límite del Sistema: " & Format(VLimiteVenta, "$###,##0.00")
                         Campo(0).BackColor = YELLOW
                         Campo(0).SelStart = 0
                         Campo(0).SelLength = Len(Campo(0).Text)
                         Campo(0).SetFocus
                         Exit Sub
                      End If
                   End If
                End If
             End If
          End If
       End If
       If Index >= 2 Then
          If Val(StripString(Campo(0).Text)) = 0 Then
             Mensaje "Favor de Capturar la Cantidad de Dólares"
             Campo(Index).Text = "0"
             Campo(0).Text = "0.00"
             Campo(0).BackColor = YELLOW
             Campo(0).SelStart = 0
             Campo(0).SelLength = Len(Campo(Index).Text)
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    If Index = 0 Then Campo(0).Text = Format(Campo(0).Text, "###,##0.00")
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "$###,##0.00")
    If Index = 2 Then Campo(2).Text = Format(Campo(2).Text, "###,##0")
    If Index = 3 Then Campo(3).Text = Format(Campo(3).Text, "###,##0")
    If Index = 4 Then Campo(4).Text = Format(Campo(4).Text, "###,##0")
    If Index = 5 Then Campo(5).Text = Format(Campo(5).Text, "###,##0")
    If Index = 6 Then Campo(6).Text = Format(Campo(6).Text, "###,##0")
    If Index = 7 Then Campo(7).Text = Format(Campo(7).Text, "###,##0")
    If Index >= 2 Then
       CalculaTotal
    End If
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Compra_Click()
    '----- Cambio de Tipo de Cambio de Compra
    If TipoMovimiento.Text = "COMPRA" Then
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Captura de Cotización"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO está autorizado para Cambiar la Cotización del Dólar en Línea"
          Exit Sub
       End If
       '----- Capturo el Nuevo Tipo de Cambio de Compra
       CantidadPASO = 0: MotivoPASO = "*"
       MBCapturaInteres.Titulo.Caption = "Nuevo Tipo de Cambio para Compra"
       MBCapturaInteres.Titulo1.Caption = "Tipo de Cambio:"
       MBCapturaInteres.Titulo2.Caption = "Motivo Cambio:"
       MBCapturaInteres.Show 1
       DoEvents
       If CantidadPASO <> 0 Then
          Compra.Caption = Format(CantidadPASO, "$###,##0.00")
          CalculaTotal
       End If
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    FechaMovimiento.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 12
    Campo(1).MaxLength = 12
    Campo(2).MaxLength = 10
    Campo(3).MaxLength = 10
    Campo(4).MaxLength = 10
    Campo(5).MaxLength = 10
    Campo(6).MaxLength = 10
    Campo(7).MaxLength = 10
    '----- Cargo Tipos de Movimientos
    TipoMovimiento.AddItem "COMPRA"
    TipoMovimiento.AddItem "VENTA"
    TipoMovimiento.ListIndex = 0
    '----- Obtengo Tipo de Cambio
    ObtengoTipoCambio NoSucursalGLOBAL
    '----- Limpiar Datos
    Limpiar
    TipoMovimiento.ListIndex = 0
End Sub
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Valido Cantidad de Dólares
    If Val(StripString(Campo(0).Text)) = 0 Then
       MensajeError "El Importe NO puede ser CERO"
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Total con Cantidad de Dólares
    If Val(StripString(Dolares(6).Caption)) <> Val(StripString(Campo(0).Text)) Then
       MensajeError "El Importe causado por los Billetes capturados es DIFERENTE a la Cantidad de Dólares"
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Valido Límites de Compra Venta
    If Val(StripString(Campo(0).Text)) > VLimiteTotal Then
       MensajeError "El Importe de Dólares NO PUEDE ser MAYOR del Límite del Sistema: " & Format(VLimiteTotal, "$###,##0.00")
       Campo(0).BackColor = YELLOW
       Campo(0).SelStart = 0
       Campo(0).SelLength = Len(Campo(0).Text)
       Campo(0).SetFocus
       Exit Sub
    End If
    If TipoMovimiento.Text = "COMPRA" Then
       If Val(StripString(Campo(0).Text)) >= VLimiteCompra Then
          MensajeError "El Monto a COMPRAR es Mayor del Límite del Sistema: " & Format(VLimiteCompra, "$###,##0.00")
          Campo(0).BackColor = YELLOW
          Campo(0).SelStart = 0
          Campo(0).SelLength = Len(Campo(0).Text)
          Campo(0).SetFocus
          Exit Sub
       End If
    Else
       If Val(StripString(Campo(0).Text)) >= VLimiteVenta Then
          MensajeError "El Monto a VENDER es Mayor del Límite del Sistema: " & Format(VLimiteVenta, "$###,##0.00")
          Campo(0).BackColor = YELLOW
          Campo(0).SelStart = 0
          Campo(0).SelLength = Len(Campo(0).Text)
          Campo(0).SetFocus
          Exit Sub
       End If
    End If
    '----- Confirmar
    If Siono("Desea Confirmar el Movimiento ? ") = True Then
       '----- Despliego Mensaje de Entrada
       If TipoMovimiento.Text = "VENTA" Then
          '----- Capturo Pago a Realizar
          CantidadPASO = 0
          MBCapturaPagosDolares.LTotal1.Caption = Dolares(6).Caption
          MBCapturaPagosDolares.LTotal2.Caption = Pesos(6).Caption
          MBCapturaPagosDolares.Show 1
          If CantidadPASO = 0 Then
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido el Importe Recibido
          If CantidadPASO < Val(StripString(Pesos(6).Caption)) Then
             Mensaje "El Importe Recibido NO puede ser menor al Total a Pagar"
             Campo(2).SetFocus
             Exit Sub
          End If
          '----- Importe Recibido
          VImporteRecibido = CantidadPASO
          '----- Despliego Cambio
          MBPagoRealizado.LTitulo.Caption = "¡¡¡ Pago Realizado con Éxito !!!"
          MBPagoRealizado.LCambio.Caption = Format(CantidadPASO - Val(StripString(Pesos(6).Caption)), "$###,##0.00")
          MBPagoRealizado.Show 1
       End If
       '----- Obtegno Número de Folio Siguiente
       FolioSiguiente = DameNumeroFolioSiguienteDolares(NoSucursalGLOBAL)
       '----- Guardo Movimiento de Dólares
       If TipoMovimiento.Text = "COMPRA" Then
          '----- C O M P R A
          Sql = "INSERT INTO SICAEDolares(NoSucursal, Folio, Fecha, TipoMovimiento, CantidadDolares, CantidadPesos, ImporteRecibido, Caja, NoUsuario, Estatus, TipoCambioPromedio, TipoCambio, B1, TC1, B5, TC5, B10, TC10, B20, TC20, B50, TC50, B100, TC100, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuarioCotizacion, MotivoCotizacion, FechaCotizacion, HoraCotizacion, HoraMovimiento) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, " & Val(StripString(Dolares(6).Caption)) & ", " & Val(StripString(Pesos(6).Caption)) & ", " & VImporteRecibido & ", " & NumeroCAJA & ", " & NoUsuarioGLOBAL & ", 'A', " & Val(StripString(Pesos(7).Caption)) & ", " & Val(StripString(Compra.Caption)) & ", " & _
                Val(Campo(2).Text) & ", " & TC(1, 1) & ", " & Val(Campo(3).Text) & ", " & TC(2, 1) & ", " & Val(Campo(4).Text) & ", " & TC(3, 1) & ", " & Val(Campo(5).Text) & ", " & TC(4, 1) & ", " & Val(Campo(6).Text) & ", " & TC(5, 1) & ", " & Val(Campo(7).Text) & ", " & TC(6, 1) & ", 0, '*', ' ', ' ', " & NoUsuarioAutorizoGLOBAL & ", '" & MotivoPASO & "', '" & IIf(NoUsuarioAutorizoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', '" & _
                IIf(NoUsuarioAutorizoGLOBAL = 0, " ", DeterminaHoraServidor()) & "', '" & DeterminaHoraServidor() & "')"
       Else
          '----- V E N T A
          Sql = "INSERT INTO SICAEDolares(NoSucursal, Folio, Fecha, TipoMovimiento, CantidadDolares, CantidadPesos, ImporteRecibido, Caja, NoUsuario, Estatus, TipoCambioPromedio, TipoCambio, B1, TC1, B5, TC5, B10, TC10, B20, TC20, B50, TC50, B100, TC100, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoUsuarioCotizacion, MotivoCotizacion, FechaCotizacion, HoraCotizacion, HoraMovimiento) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 2, " & Val(StripString(Dolares(6).Caption)) & ", " & Val(StripString(Pesos(6).Caption)) & ", " & VImporteRecibido & ", " & NumeroCAJA & ", " & NoUsuarioGLOBAL & ", 'A', " & Val(StripString(Pesos(7).Caption)) & ", " & Val(StripString(Venta.Caption)) & ", " & _
                Val(Campo(2).Text) & ", " & TC(1, 2) & ", " & Val(Campo(3).Text) & ", " & TC(2, 2) & ", " & Val(Campo(4).Text) & ", " & TC(3, 2) & ", " & Val(Campo(5).Text) & ", " & TC(4, 2) & ", " & Val(Campo(6).Text) & ", " & TC(5, 2) & ", " & Val(Campo(7).Text) & ", " & TC(6, 2) & ", 0, '*', ' ', ' ', " & NoUsuarioAutorizoGLOBAL & ", '" & MotivoPASO & "', '" & IIf(NoUsuarioAutorizoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', '" & _
                IIf(NoUsuarioAutorizoGLOBAL = 0, " ", DeterminaHoraServidor()) & "', '" & DeterminaHoraServidor() & "')"
       End If
       SCONEXION.Execute (Sql)
       '----- Imprimo Ticket de Dólares
       If ConTICKET = "SI" Then
          ImprimeTicketDolares FolioSiguiente
       End If
       '----- Despliego Mensjae de Compra
       If TipoMovimiento.Text = "COMPRA" Then
          '----- Despliego Compra de Dólares
          MBBoletaAsignada.LMetodo.Caption = "COMPRA DE DOLARES"
          MBBoletaAsignada.LTitulo.Caption = "Cantidad de Dólares a Recibir"
          MBBoletaAsignada.LFolio.Caption = Dolares(6).Caption
          MBBoletaAsignada.LImporte.Caption = "Importe a Entregar"
          MBBoletaAsignada.LPrestamo.Caption = Pesos(6).Caption
          MBBoletaAsignada.Show 1
       End If
    End If
    '----- Limpiar Datos
    Limpiar
    TipoMovimiento.ListIndex = 0
    TipoMovimiento.SetFocus
End Sub
Private Sub Mnu_Opciones_Limpiar_Click()
    '----- Limpiar Datos
    Limpiar
    TipoMovimiento.ListIndex = 0
    TipoMovimiento.SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Salir
    Unload Me
End Sub
Private Sub TipoMovimiento_Click()
    '----- Valido si es Compra o Venta
    If TipoMovimiento.Text = "COMPRA" Then
       TituloPesos.Visible = False
       Campo(1).Enabled = False
       Campo(1).Visible = False
       Limpiar
    Else
       TituloPesos.Visible = True
       Campo(1).Enabled = True
       Campo(1).Visible = True
       Limpiar
    End If
    CalculaTotal
End Sub
Private Sub TipoMovimiento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoMovimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1 '----- Confirmar Movimiento de Dólares
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Limpiar
                Mnu_Opciones_Limpiar_Click
           Case Is = 3 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Datos
    Campo(0).Text = "0.00"
    Campo(1).Text = "$0.00"
    Campo(2).Text = "0"
    Campo(3).Text = "0"
    Campo(4).Text = "0"
    Campo(5).Text = "0"
    Campo(6).Text = "0"
    Campo(7).Text = "0"
    Dolares(0).Caption = "0.00"
    Dolares(1).Caption = "0.00"
    Dolares(2).Caption = "0.00"
    Dolares(3).Caption = "0.00"
    Dolares(4).Caption = "0.00"
    Dolares(5).Caption = "0.00"
    Dolares(6).Caption = "0.00"
    Pesos(0).Caption = "$0.00"
    Pesos(1).Caption = "$0.00"
    Pesos(2).Caption = "$0.00"
    Pesos(3).Caption = "$0.00"
    Pesos(4).Caption = "$0.00"
    Pesos(5).Caption = "$0.00"
    Pesos(6).Caption = "$0.00"
    Pesos(7).Caption = "$0.00"
    ObtengoTipoCambio NoSucursalGLOBAL
    CantidadPASO = 0
    MotivoPASO = "*"
    VTipoCambioPromedio = 0
    NoUsuarioAutorizoGLOBAL = 0
End Sub
Private Sub ObtengoTipoCambio(S As Integer)
    '----- Obtengo el Tipo de Cambio y Datos
    Sql = "SELECT * FROM SICAECotizacionDolares WHERE NoSucursal = " & S
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Compra.Caption = IIf(IsNull(D0!Compra), "$0.00", Format(D0!Compra, "$###,##0.00"))
       Venta.Caption = IIf(IsNull(D0!Venta), "$0.00", Format(D0!Venta, "$###,##0.00"))
       UnDolar.Caption = IIf(IsNull(D0!Dolar), "$0.00", Format(D0!Dolar, "$###,##0.00"))
       VLimiteCompra = IIf(IsNull(D0!LimiteCompra), 0, D0!LimiteCompra)
       VLimiteVenta = IIf(IsNull(D0!LimiteVenta), 0, D0!LimiteVenta)
       VLimiteTotal = IIf(IsNull(D0!LimiteTotal), 0, D0!LimiteTotal)
       TC(1, 1) = IIf(IsNull(D0!Compra), 0, D0!Compra)
       TC(2, 1) = IIf(IsNull(D0!Compra), 0, D0!Compra)
       TC(3, 1) = IIf(IsNull(D0!Compra), 0, D0!Compra)
       TC(4, 1) = IIf(IsNull(D0!Compra), 0, D0!Compra)
       TC(5, 1) = IIf(IsNull(D0!Compra), 0, D0!Compra)
       TC(6, 1) = IIf(IsNull(D0!Compra), 0, D0!Compra)
       TC(1, 2) = IIf(IsNull(D0!Venta), 0, D0!Venta)
       TC(2, 2) = IIf(IsNull(D0!Venta), 0, D0!Venta)
       TC(3, 2) = IIf(IsNull(D0!Venta), 0, D0!Venta)
       TC(4, 2) = IIf(IsNull(D0!Venta), 0, D0!Venta)
       TC(5, 2) = IIf(IsNull(D0!Venta), 0, D0!Venta)
       TC(6, 2) = IIf(IsNull(D0!Venta), 0, D0!Venta)
    Else
       Compra.Caption = "$0.00"
       Venta.Caption = "$0.00"
       UnDolar.Caption = "$0.00"
       VLimiteCompra = 0
       VLimiteVenta = 0
       VLimiteTotal = 0
       TC(1, 1) = 0: TC(2, 1) = 0: TC(3, 1) = 0: TC(4, 1) = 0: TC(5, 1) = 0: TC(6, 1) = 0
       TC(1, 2) = 0: TC(2, 2) = 0: TC(3, 2) = 0: TC(4, 2) = 0: TC(5, 2) = 0: TC(6, 2) = 0
    End If
End Sub
Private Sub CalculaTotal()
    '----- Calculo Totales Dólares
    Dolares(0).Caption = Format(Val(StripString(Campo(2).Text)) * 1, "###,##0.00")
    Dolares(1).Caption = Format(Val(StripString(Campo(3).Text)) * 5, "###,##0.00")
    Dolares(2).Caption = Format(Val(StripString(Campo(4).Text)) * 10, "###,##0.00")
    Dolares(3).Caption = Format(Val(StripString(Campo(5).Text)) * 20, "###,##0.00")
    Dolares(4).Caption = Format(Val(StripString(Campo(6).Text)) * 50, "###,##0.00")
    Dolares(5).Caption = Format(Val(StripString(Campo(7).Text)) * 100, "###,##0.00")
    '----- Calculo Totales Pesos
    If TipoMovimiento.Text = "COMPRA" Then
       '----- C o m p r a
       Pesos(0).Caption = Format(Val(StripString(Dolares(0).Caption)) * Val(StripString(UnDolar.Caption)), "$###,##0.00")
       Pesos(1).Caption = Format(Val(StripString(Dolares(1).Caption)) * Val(StripString(Compra.Caption)), "$###,##0.00")
       Pesos(2).Caption = Format(Val(StripString(Dolares(2).Caption)) * Val(StripString(Compra.Caption)), "$###,##0.00")
       Pesos(3).Caption = Format(Val(StripString(Dolares(3).Caption)) * Val(StripString(Compra.Caption)), "$###,##0.00")
       Pesos(4).Caption = Format(Val(StripString(Dolares(4).Caption)) * Val(StripString(Compra.Caption)), "$###,##0.00")
       Pesos(5).Caption = Format(Val(StripString(Dolares(5).Caption)) * Val(StripString(Compra.Caption)), "$###,##0.00")
    Else
       '----- V e n t a
       Pesos(0).Caption = Format(Val(StripString(Dolares(0).Caption)) * Val(StripString(Venta.Caption)), "$###,##0.00")
       Pesos(1).Caption = Format(Val(StripString(Dolares(1))) * Val(StripString(Venta.Caption)), "$###,##0.00")
       Pesos(2).Caption = Format(Val(StripString(Dolares(2))) * Val(StripString(Venta.Caption)), "$###,##0.00")
       Pesos(3).Caption = Format(Val(StripString(Dolares(3))) * Val(StripString(Venta.Caption)), "$###,##0.00")
       Pesos(4).Caption = Format(Val(StripString(Dolares(4))) * Val(StripString(Venta.Caption)), "$###,##0.00")
       Pesos(5).Caption = Format(Val(StripString(Dolares(5))) * Val(StripString(Venta.Caption)), "$###,##0.00")
    End If
    '----- Calculo Totales
    Dolares(6).Caption = 0
    Pesos(6).Caption = 0
    For I = 0 To 5
        Dolares(6).Caption = Val(StripString(Dolares(6).Caption)) + Val(StripString(Dolares(I).Caption))
        Pesos(6).Caption = Val(StripString(Pesos(6).Caption)) + Val(StripString(Pesos(I).Caption))
    Next I
    '----- Calculo Total de Billetes
    TotalBilletes.Caption = Val(Campo(2).Text) + Val(Campo(3).Text) + Val(Campo(4).Text) + Val(Campo(5).Text) + Val(Campo(6).Text) + Val(Campo(7).Text)
    '----- Calculo Tipo de Cambio Promedio
    If Val(StripString(Dolares(6).Caption)) <> 0 Then
       VTipoCambioPromedio = Val(StripString(Pesos(6).Caption)) / Val(StripString(Dolares(6).Caption))
    End If
    '----- Despliego Totalea
    Dolares(6).Caption = Format(Val(StripString(Dolares(6).Caption)), "###,##0.00")
    Pesos(6).Caption = Format(RedondeaCentavos(Val(StripString(Pesos(6).Caption))), "$###,##0.00")
    Pesos(7).Caption = Format(VTipoCambioPromedio, "$###,##0.00")
End Sub
Private Sub UnDolar_Click()
    '----- Cambio de Tipo de Cambio de 1 Dólar
    If TipoMovimiento.Text = "COMPRA" Then
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Captura de Cotización"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO está autorizado para Cambiar la Cotización del Dólar en Línea"
          Exit Sub
       End If
       '----- Capturo el Nuevo Tipo de Cambio de Compra
       CantidadPASO = 0: MotivoPASO = "*"
       MBCapturaInteres.Titulo.Caption = "Nuevo Tipo de Cambio para 1 Dólar"
       MBCapturaInteres.Titulo1.Caption = "Tipo de Cambio:"
       MBCapturaInteres.Titulo2.Caption = "Motivo Cambio:"
       MBCapturaInteres.Show 1
       DoEvents
       If CantidadPASO <> 0 Then
          UnDolar.Caption = Format(CantidadPASO, "$###,##0.00")
          CalculaTotal
       End If
    End If
End Sub
Private Sub Venta_DblClick()
    '----- Cambio de Tipo de Cambio de Venta
    If TipoMovimiento.Text = "VENTA" Then
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Captura de Cotización"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO está autorizado para Cambiar la Cotización del Dólar en Línea"
          Exit Sub
       End If
       '----- Capturo el Nuevo Tipo de Cambio
       CantidadPASO = 0: MotivoPASO = "*"
       MBCapturaInteres.Titulo.Caption = "Nuevo Tipo de Cambio para Ventas"
       MBCapturaInteres.Titulo1.Caption = "Tipo de Cambio:"
       MBCapturaInteres.Titulo2.Caption = "Motivo Cambio:"
       MBCapturaInteres.Show 1
       DoEvents
       If CantidadPASO <> 0 Then
          Venta.Caption = Format(CantidadPASO, "$###,##0.00")
          CalculaTotal
       End If
    End If
End Sub
Private Sub ImprimeTicketDolares(F As Long)
    '----- Impresión de Tickets de Dólares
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
    If TipoMovimiento.Text = "COMPRA" Then
       Printer.Print AjustaCentro("COMPRA DE DOLARES ", 20)
    Else
       Printer.Print AjustaCentro("VENTA DE DOLARES ", 20)
    End If
    Printer.FontSize = 18
    Printer.Print AjustaCentro("FOLIO  " & F, 16)
    Printer.FontBold = False: Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print "------------------------------"
    Printer.FontSize = 9
    If TipoMovimiento.Text = "COMPRA" Then
       Printer.Print " DOLARES RECIBIDOS: " + AjustaDer(Format(Val(StripString(Dolares(6).Caption)), "###,##0.00"), 11)
       Printer.Print " IMPORTE ENTREGADO: " + AjustaDer(Format(Val(StripString(Pesos(6).Caption)), "$###,##0.00"), 11)
       Printer.Print " TIPO DE CAMBIO   : " + AjustaDer(Format(Val(StripString(Pesos(7).Caption)), "$###,##0.00"), 11)
    Else
       Printer.Print " CANTIDAD DOLARES: " + AjustaDer(Format(Val(StripString(Dolares(6).Caption)), "###,##0.00"), 11)
       Printer.Print " TIPO DE CAMBIO  : " + AjustaDer(Format(Val(StripString(Pesos(7).Caption)), "$###,##0.00"), 11)
    End If
    Printer.FontSize = 10
    Printer.Print "------------------------------"
    If TipoMovimiento.Text = "VENTA" Then
       Printer.FontSize = 9
       Printer.Print " TOTAL A PAGAR   : " + AjustaDer(Format(Val(StripString(Pesos(6).Caption)), "$###,##0.00"), 11)
       Printer.Print " SU PAGO         : " + AjustaDer(Format(CantidadPASO, "$###,##0.00"), 11)
       Printer.Print " CAMBIO          : " + AjustaDer(Format(CantidadPASO - Val(StripString(Pesos(6).Caption)), "$###,##0.00"), 11)
       Printer.FontSize = 10
       Printer.Print "------------------------------"
    End If
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 18) + " (" & NumeroCAJA & ")"
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
End Sub

