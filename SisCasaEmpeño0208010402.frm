VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasFlujoDolares 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Flujo de Caja: Dólares"
   ClientHeight    =   6825
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8325
   Icon            =   "SisCasaEmpeño0208010402.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   8325
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FBoleta 
      Height          =   2535
      Left            =   60
      TabIndex        =   36
      Top             =   1740
      Width           =   8235
      Begin SicaeMATAMOROS.AutoCompleteCombo SucursalOrigen 
         Height          =   315
         Left            =   1260
         TabIndex        =   1
         Top             =   240
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   1
         Left            =   1260
         TabIndex        =   8
         Top             =   2040
         Width           =   1635
      End
      Begin VB.ComboBox Motivo 
         Height          =   315
         Left            =   1260
         TabIndex        =   5
         Top             =   960
         Width           =   6855
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   1260
         TabIndex        =   7
         Top             =   1680
         Width           =   6855
      End
      Begin VB.ComboBox Sociedad 
         Height          =   315
         Left            =   1260
         TabIndex        =   6
         Top             =   1320
         Width           =   6855
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo SucursalDestino 
         Height          =   315
         Left            =   1260
         TabIndex        =   3
         Top             =   600
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo UsuarioOrigen 
         Height          =   315
         Left            =   4920
         TabIndex        =   2
         Top             =   240
         Width           =   3195
         _ExtentX        =   5636
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin SicaeMATAMOROS.AutoCompleteCombo UsuarioDestino 
         Height          =   315
         Left            =   4920
         TabIndex        =   4
         Top             =   600
         Width           =   3195
         _ExtentX        =   5636
         _ExtentY        =   556
         BackColor       =   -2147483643
         FontItalic      =   0   'False
         FontName        =   "Tahoma"
         FontSize        =   8.25
         ForeColor       =   -2147483640
         Text            =   ""
      End
      Begin VB.Label Label4 
         Caption         =   "Destino:"
         Height          =   195
         Left            =   180
         TabIndex        =   44
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label3 
         Caption         =   "Origen:"
         Height          =   195
         Left            =   180
         TabIndex        =   43
         Top             =   300
         Width           =   1755
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   180
         TabIndex        =   42
         Top             =   1020
         Width           =   2115
      End
      Begin VB.Label Label5 
         Caption         =   "Observación:"
         Height          =   195
         Left            =   180
         TabIndex        =   41
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label Label6 
         Caption         =   "Importe:"
         Height          =   195
         Left            =   180
         TabIndex        =   40
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Label8 
         Caption         =   "Sociedad:"
         Height          =   195
         Left            =   180
         TabIndex        =   39
         Top             =   1380
         Width           =   2115
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4140
         TabIndex        =   38
         Top             =   300
         Width           =   795
      End
      Begin VB.Label Label10 
         Caption         =   "Usuario:"
         Height          =   195
         Left            =   4140
         TabIndex        =   37
         Top             =   660
         Width           =   795
      End
   End
   Begin VB.Frame FDenominacion 
      Height          =   2535
      Left            =   60
      TabIndex        =   20
      Top             =   4260
      Width           =   8235
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1320
         TabIndex        =   9
         Top             =   600
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1320
         TabIndex        =   10
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   4
         Left            =   1320
         TabIndex        =   11
         Top             =   1320
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   5340
         TabIndex        =   12
         Top             =   600
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   6
         Left            =   5340
         TabIndex        =   13
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   7
         Left            =   5340
         TabIndex        =   14
         Top             =   1320
         Width           =   915
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "DENOMINACION DE BILLETES"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   180
         TabIndex        =   35
         Top             =   240
         Width           =   7755
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $100:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   34
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Denominacion 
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
         Index           =   0
         Left            =   2340
         TabIndex        =   33
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $50:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   32
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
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
         Index           =   1
         Left            =   2340
         TabIndex        =   31
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $20:"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   30
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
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
         Index           =   2
         Left            =   2340
         TabIndex        =   29
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $10:"
         Height          =   195
         Index           =   3
         Left            =   4200
         TabIndex        =   28
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Denominacion 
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
         Index           =   3
         Left            =   6360
         TabIndex        =   27
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $5:"
         Height          =   195
         Index           =   4
         Left            =   4200
         TabIndex        =   26
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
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
         Index           =   4
         Left            =   6360
         TabIndex        =   25
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $1:"
         Height          =   195
         Index           =   5
         Left            =   4200
         TabIndex        =   24
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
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
         Index           =   5
         Left            =   6360
         TabIndex        =   23
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label LTotal 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   675
         Left            =   4200
         TabIndex        =   22
         Top             =   1740
         Width           =   3735
      End
      Begin VB.Label LBillete 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   675
         Left            =   180
         TabIndex        =   21
         Top             =   1740
         Width           =   3735
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   15
      Top             =   900
      Width           =   8235
      Begin VB.ComboBox TipoMovimiento 
         Height          =   315
         Left            =   1500
         TabIndex        =   0
         Top             =   300
         Width           =   1575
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
         TabIndex        =   19
         Top             =   300
         Width           =   4215
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   3240
         TabIndex        =   17
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Movimiento:"
         Height          =   195
         Left            =   180
         TabIndex        =   16
         Top             =   360
         Width           =   1335
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   18
      Top             =   0
      Width           =   8325
      _ExtentX        =   14684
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
            Object.ToolTipText     =   "Guarda Movimiento de Flujo de Dólares"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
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
      Left            =   120
      Top             =   7020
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
            Picture         =   "SisCasaEmpeño0208010402.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":4FFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010402.frx":58D6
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
Attribute VB_Name = "MBUtileriasFlujoDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasFlujoDolares
'   ARCHIVO     : SisCasaEmpeño0208010402.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: FLUJO DE CAJA: DOLARES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VTotal As Double
Dim VBillete As Double
Dim FolioSiguiente As Long
Dim VCajaCorporativo As Integer
Dim FechaPROCESO As String
Private Sub Campo_Change(Index As Integer)
    Select Case Index
           Case Is = 2
                Denominacion(0) = Format(Val(Campo(2).Text) * 100, "$###,###,##0.00")
           Case Is = 3
                Denominacion(1) = Format(Val(Campo(3).Text) * 50, "$###,###,##0.00")
           Case Is = 4
                Denominacion(2) = Format(Val(Campo(4).Text) * 20, "$###,###,##0.00")
           Case Is = 5
                Denominacion(3) = Format(Val(Campo(5).Text) * 10, "$###,###,##0.00")
           Case Is = 6
                Denominacion(4) = Format(Val(Campo(6).Text) * 5, "$###,###,##0.00")
           Case Is = 7
                Denominacion(5) = Format(Val(Campo(7).Text) * 1, "$###,###,##0.00")
    End Select
    '----- Calculo Total
    CalculaTotales
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    If Index = 1 Then
       Campo(1).Text = Format(Campo(1).Text, "#########0.00")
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
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index = 1 Then
       Campo(1).Text = Format(Campo(1).Text, "$###,###,###0.00")
    End If
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Usuarios Capturados
    If Vacio(UsuarioOrigen.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos un Usuario" & Salto & _
               "dado de alta en el Catálogo de Usuarios"
       Unload Me
       Exit Sub
    End If
    If Vacio(UsuarioDestino.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos un Usuario" & Salto & _
               "dado de alta en el Catálogo de Usuarios"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Sucursales Capturadas
    If Vacio(SucursalOrigen.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos una Sucursal" & Salto & _
               "dada de alta en el Catálogo de Sucursales"
       Unload Me
       Exit Sub
    End If
    If Vacio(SucursalDestino.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos una Sucursal" & Salto & _
               "dada de alta en el Catálogo de Sucursales"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Sociedades Capturadas
    If Vacio(Sociedad.Text) = "S" Then
       Mensaje "NO puede haber Aportaciones o Retiros si no existe al menos una Sociedad" & Salto & _
               "dada de alta en el Catálogo de Sociedades"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Proceso
    FechaPROCESO = FechaSISTEMA
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 60
    Campo(1).MaxLength = 16
    Campo(2).MaxLength = 8
    Campo(3).MaxLength = 8
    Campo(4).MaxLength = 8
    Campo(5).MaxLength = 8
    Campo(6).MaxLength = 8
    Campo(7).MaxLength = 8
    '----- Cargo Tipos de Movimiento
    TipoMovimiento.AddItem "APORTACION"
    TipoMovimiento.AddItem "RETIRO"
    TipoMovimiento.ListIndex = 0
    '----- Cargo Motivos
    CargoMotivos
    '----- Cargo Usuarios
    CargoUsuarios
    '----- Cargo Sucursales
    CargoSucursales
    '----- Cargo Sociedades
    CargoSociedades
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub LFechaPago_DblClick()
    '----- Determino Fecha de Movimiento
    If PrimerCierre() = "NO" Then
       If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "NO" Then
          If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
             '----- Verifico Autorización de Cambio de Fecha
             SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
             SWAutorizado = False
             NoUsuarioAutorizoGLOBAL = 0
             MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cambio de Fecha"
             MBCapturaUsuario.Show 1
             DoEvents
             If SWAutorizado = False Then
                Mensaje "Usted NO está autorizado para Cambiar la Fecha"
                Exit Sub
             End If
             '----- Retrocedo 1 día la Fecha de Proceso
             FechaPROCESO = FechaSISTEMACierre
          Else
             FechaPROCESO = FechaSISTEMA
          End If
       Else
          FechaPROCESO = FechaSISTEMA
       End If
    Else
       FechaPROCESO = FechaSISTEMA
    End If
    '----- Despliego Fecha de Proceso
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
End Sub
Private Sub Motivo_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Motivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido si ya se hizo la Transacción
                If SucursalOrigen.Enabled = False Then
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Valido Fecha Cerrada
                If ValidaCierre(Format(FechaPROCESO, "yyyymmdd")) = "SI" Then
                   MensajeError "Fecha CERRADA, Movimiento NO Procede"
                   Limpiar
                   TipoMovimiento.SetFocus
                   Exit Sub
                End If
                '----- Recalculo Totales
                CalculaTotales
                '----- Valido que cuadre la Cifra de Control
                If Val(StripString(Campo(1).Text)) <> Val(StripString(LTotal.Caption)) Then
                   MensajeError "El Importe NO Cuadra con la suma en Dólares de los Billetes"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido que Exista un Importe
                If Val(StripString(Campo(1).Text)) = 0 Then
                   MensajeError "El Importe de la suma en Dólares es Inválida"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido Importe con más de 1 Punto DECIMAL
                If ValidaPuntos(Campo(1).Text) = "SI" Then
                   MensajeError "El Importe es Inválido porque tiene más de 1 Punto Decimal"
                   Campo(1).BackColor = YELLOW
                   Campo(1).SelStart = 0
                   Campo(1).SelLength = Len(Campo(1).Text)
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Origen
                Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalOrigen.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Nombre de la Sucursal Origen NO Existe"
                   SucursalOrigen.SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Destino
                Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalDestino.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Nombre de la Sucursal Destino NO Existe"
                   SucursalDestino.SetFocus
                   Exit Sub
                End If
                '----- Valido Usuario Origen
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                                       "Usuario = '" & UsuarioOrigen.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Usuario Origen NO Existe"
                   UsuarioOrigen.SetFocus
                   Exit Sub
                End If
                '----- Valido Usuario Destino
                Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                                       "Usuario = '" & UsuarioDestino.Text & "'"
                Set D1 = New ADODB.Recordset
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D1, "") = True Then
                   MensajeError "El Usuario Destino NO Existe"
                   UsuarioDestino.SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Origen CORPORATIVO
                If SucursalOrigen.Text = "CORPORATIVO" And UsuarioOrigen.Text <> "CORPORATIVO" Then
                   Mensaje "Si la Sucursal Origen es CORPORATIVO el Usuario Origen tambien debe de serlo"
                   UsuarioOrigen.SetFocus
                   Exit Sub
                End If
                '----- Valido Sucursal Destino CORPORATIVO
                If SucursalDestino.Text = "CORPORATIVO" And UsuarioDestino.Text <> "CORPORATIVO" Then
                   Mensaje "Si la Sucursal Destino es CORPORATIVO el Usuario Destino tambien debe de serlo"
                   UsuarioDestino.SetFocus
                   Exit Sub
                End If
                '----- Valido Transacción INTERNA
                If SucursalDestino.Text = SucursalOrigen.Text Then
                   If SucursalOrigen.Text <> "CORPORATIVO" And SucursalDestino.Text <> "CORPORATIVO" Then
                      If UsuarioDestino.Text = "CORPORATIVO" Or UsuarioOrigen.Text = "CORPORATIVO" Then
                         Mensaje "La Transacción es INTERNA, ninguno de los usuarios puede ser" & Salto & _
                                 "CORPORATIVO"
                         UsuarioDestino.SetFocus
                         Exit Sub
                      End If
                   End If
                End If
                '----- Valido Caja Corporativo
                If SucursalDestino.Text = "CORPORATIVO" Or SucursalOrigen.Text = "CORPORATIVO" Or UsuarioDestino.Text = "CORPORATIVO" Or UsuarioOrigen.Text = "CORPORATIVO" Then
                   VCajaCorporativo = 1
                Else
                   VCajaCorporativo = 0
                End If
                '----- Confirmar Movimiento de Aportación o Retiro de Dólares
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   Screen.MousePointer = 11
                   '----- Obtengo Folio Siguiente
                   FolioSiguiente = DameNumeroFolioSiguienteAportacionRetiroDLLS(NoSucursalGLOBAL, Trim(TipoMovimiento.Text))
                   If TipoMovimiento.Text = "APORTACION" Then
                      '----- Grabo Aportación de Dóalres
                      Sql = "INSERT INTO SICAEAportacionesDolares(NoSucursal, FolioAportacion, FechaAportacion, NoUsuarioOrigen, NoUsuarioDestino, Motivo, Observacion, Importe, B100, B50, B20, B10, B5, B1, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoSucursalOrigen, NoSucursalDestino, Sociedad, CajaCorporativo, Caja) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaPROCESO, "yyyymmdd") & "', " & DameNumeroUsuario(UsuarioOrigen.Text) & ", " & DameNumeroUsuario(UsuarioDestino.Text) & ", " & Val(Left(Motivo.Text, 3)) & ", '" & Campo(0).Text & "', " & Val(StripString(Campo(1).Text)) & ", " & Val(Campo(2).Text) & ", " & Val(Campo(3).Text) & ", " & Val(Campo(4).Text) & ", " & _
                            Val(Campo(5).Text) & ", " & Val(Campo(6).Text) & ", " & Val(Campo(7).Text) & ", 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroSucursal(SucursalOrigen.Text) & ", " & DameNumeroSucursal(SucursalDestino.Text) & ", " & DameNumeroSociedad(Sociedad.Text) & ", " & VCajaCorporativo & ", " & NumeroCAJA & ")"
                      SCONEXION.Execute (Sql)
                   Else
                      '----- Grabo Aportación de Dólares
                      Sql = "INSERT INTO SICAERetirosDolares(NoSucursal, FolioRetiro, FechaRetiro, NoUsuarioOrigen, NoUsuarioDestino, Motivo, Observacion, Importe, B100, B50, B20, B10, B5, B1, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, NoSucursalOrigen, NoSucursalDestino, Sociedad, CajaCorporativo, Caja) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaPROCESO, "yyyymmdd") & "', " & DameNumeroUsuario(UsuarioOrigen.Text) & ", " & DameNumeroUsuario(UsuarioDestino.Text) & ", " & Val(Left(Motivo.Text, 3)) & ", '" & Campo(0).Text & "', " & Val(StripString(Campo(1).Text)) & ", " & Val(Campo(2).Text) & ", " & Val(Campo(3).Text) & ", " & Val(Campo(4).Text) & ", " & _
                            Val(Campo(5).Text) & ", " & Val(Campo(6).Text) & ", " & Val(Campo(7).Text) & ", 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroSucursal(SucursalOrigen.Text) & ", " & DameNumeroSucursal(SucursalDestino.Text) & ", " & DameNumeroSociedad(Sociedad.Text) & ", " & VCajaCorporativo & ", " & NumeroCAJA & ")"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Imprimo Ticket de Aportación o Retiro de Dólares
                   If ConTICKET = "SI" Then
                      ImprimeTicketAportacionRetiroDolares FolioSiguiente
                   End If
                   Screen.MousePointer = 0
                End If
           
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                TipoMovimiento.SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
    '----- Limpio Campos
    Limpiar
    TipoMovimiento.SetFocus
End Sub
Private Sub Sociedad_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Sociedad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub SucursalDestino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub SucursalDestino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Sucursal Destino
       Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalDestino.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Nombre de la Sucursal Destino NO Existe"
          SucursalDestino.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub SucursalOrigen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub SucursalOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Sucursal Origen
       Sql = "SELECT * FROM SICAEDatosSucursales WHERE NombreSucursal = '" & SucursalOrigen.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Nombre de la Sucursal Origen NO Existe"
          SucursalOrigen.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub TipoMovimiento_Click()
    CargoMotivos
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
       TipoMovimiento.Enabled = False
       UsuarioOrigen.Enabled = True
       UsuarioDestino.Enabled = True
       SucursalOrigen.Enabled = True
       SucursalDestino.Enabled = True
       Sociedad.Enabled = True
       Motivo.Enabled = True
       For I = 0 To 7: Campo(I).Enabled = True: Next I
       SucursalOrigen.SetFocus
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Guardar Movimiento de Aportación o Retiro Dólares
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub UsuarioDestino_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub UsuarioDestino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Usuario Destino
       Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                              "Usuario = '" & UsuarioDestino.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Usuario Destino NO Existe"
          UsuarioDestino.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub UsuarioOrigen_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub UsuarioOrigen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       '----- Valido Usuario Origen
       Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                              "Usuario = '" & UsuarioOrigen.Text & "'"
       Set D1 = New ADODB.Recordset
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Usuario Origen NO Existe"
          UsuarioOrigen.SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
    KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    Denominacion(0).Caption = "$0.00"
    Denominacion(1).Caption = "$0.00"
    Denominacion(2).Caption = "$0.00"
    Denominacion(3).Caption = "$0.00"
    Denominacion(4).Caption = "$0.00"
    Denominacion(5).Caption = "$0.00"
    Campo(0).Text = ""
    Campo(1).Text = "0.00"
    Campo(2).Text = "0"
    Campo(3).Text = "0"
    Campo(4).Text = "0"
    Campo(5).Text = "0"
    Campo(6).Text = "0"
    Campo(7).Text = "0"
    LTotal.Caption = "$0.00"
    LBillete.Caption = "0"
    TipoMovimiento.Enabled = True
    UsuarioOrigen.Enabled = False
    UsuarioDestino.Enabled = False
    SucursalOrigen.Enabled = False
    SucursalDestino.Enabled = False
    Sociedad.Enabled = False
    Motivo.Enabled = False
    For I = 0 To 7: Campo(I).Enabled = False: Next I
    TipoMovimiento.ListIndex = 0
    If Vacio(UsuarioOrigen.Text) = "N" Then UsuarioOrigen.ListIndex = 0
    If Vacio(UsuarioDestino.Text) = "N" Then UsuarioDestino.ListIndex = 0
    If Vacio(SucursalOrigen.Text) = "N" Then SucursalOrigen.ListIndex = 0
    If Vacio(SucursalDestino.Text) = "N" Then SucursalDestino.ListIndex = 0
    If Vacio(Sociedad.Text) = "N" Then Sociedad.ListIndex = 0
    SucursalOrigen.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    SucursalDestino.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    Motivo.ListIndex = 0
    FechaPROCESO = FechaSISTEMA
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
End Sub
Private Sub CargoMotivos()
    '----- Cargo Motivos
    Motivo.Clear
    If TipoMovimiento.Text = "APORTACION" Then
       Motivo.AddItem "001: VENTA"
       Motivo.AddItem "002: REPOSICION"
       Motivo.AddItem "003: OTROS"
    Else
       Motivo.AddItem "001: EXCEDENTE EN EL DIA"
       Motivo.AddItem "002: EXCEDENTE FINAL"
       Motivo.AddItem "003: OTROS"
    End If
    Motivo.ListIndex = 0
End Sub
Private Sub CargoUsuarios()
    '----- Cargo Usuarios
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral WHERE Actividad = 1 AND " & _
                                                           "Usuario <> 'ADMINISTRADOR' " & _
                                                           "ORDER BY Usuario"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       UsuarioOrigen.Clear
       UsuarioDestino.Clear
       While Not D1.EOF
             '----- Agrego Usuario
             UsuarioOrigen.AddItem Trim(D1!Usuario)
             UsuarioDestino.AddItem Trim(D1!Usuario)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       UsuarioOrigen.ListIndex = 0
       UsuarioDestino.ListIndex = 0
    End If
End Sub
Private Sub CargoSucursales()
    '----- Cargo Sucursales
    Sql = "SELECT * FROM SICAEDatosSucursales ORDER BY NombreSucursal"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       SucursalOrigen.Clear
       SucursalDestino.Clear
       While Not D1.EOF
             '----- Agrego Sucursales
             SucursalOrigen.AddItem Trim(D1!NombreSucursal)
             SucursalDestino.AddItem Trim(D1!NombreSucursal)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       SucursalOrigen.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       SucursalDestino.Text = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    End If
End Sub
Private Sub CargoSociedades()
    '----- Cargo Sociedades
    Sql = "SELECT * FROM SICAEDatosSocios ORDER BY NombreSocio"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Sociedad.Clear
       While Not D1.EOF
             '----- Agrego Socios
             Sociedad.AddItem Trim(D1!NombreSocio)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Sociedad.ListIndex = 0
    End If
End Sub
Private Sub CalculaTotales()
    '----- Calculo Totales de Denominación
    VTotal = 0: VBillete = 0
    '----- Sumo Importe en Pesos
    For I = 0 To 5
        VTotal = VTotal + Val(StripString(Denominacion(I).Caption))
    Next I
    '----- Sumo Cantidad de Billetes
    For I = 2 To 7
        VBillete = VBillete + Val(Campo(I).Text)
    Next I
    '----- Despliego Valores
    LTotal.Caption = Format(VTotal, "$###,###,##0.00")
    LBillete.Caption = Format(VBillete, "###,##0")
End Sub
Private Sub ImprimeTicketAportacionRetiroDolares(F As Long)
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
    Printer.Print " " + AjustaCentro(Trim(TipoMovimiento.Text), 20)
    Printer.Print " " + AjustaCentro("D O L A R E S", 20)
    If VCajaCorporativo = 1 Then
       Printer.Print " " + AjustaCentro("CORPORATIVO", 20)
    Else
       Printer.Print " " + AjustaCentro("I N T E R N A", 20)
    End If
    Printer.FontSize = 5: Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " "
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " ORIGEN : " + Mid(SucursalOrigen.Text, 1, 21)
    Printer.Print "          " + Mid(UsuarioOrigen.Text, 1, 21)
    Printer.Print " DESTINO: " + Mid(SucursalDestino.Text, 1, 21)
    Printer.Print "          " + Mid(UsuarioDestino.Text, 1, 21)
    Printer.Print " MOTIVO : " + Mid(Motivo.Text, 6, 21)
    Printer.Print " IMPORTE: " + Format(Val(StripString(Campo(1).Text)), "$###,###,##0.00") + " DLLS"
    If Vacio(Campo(0).Text) = "N" Then
       Printer.Print " OBSERVACION: "
       Printer.Print " " + Mid(Campo(0).Text, 1, 30)
       If Vacio(Mid(Campo(0).Text, 31, 30)) = "N" Then
          Printer.Print " " + Mid(Campo(0).Text, 31, 30)
       End If
    End If
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(Trim(UsuarioOrigen.Text), 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(Trim(UsuarioDestino.Text), 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaPROCESO, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

