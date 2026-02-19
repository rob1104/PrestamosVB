VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MEUtileriasVentasElectronicosReimpresionNota 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Utilerías: Venta de Electrónicos: Re-Impresión de Notas de Mostrador"
   ClientHeight    =   4695
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9435
   Icon            =   "SisCasaEmpeño0210050306.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4695
   ScaleWidth      =   9435
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   9315
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2040
         Picture         =   "SisCasaEmpeño0210050306.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   4680
         TabIndex        =   2
         Top             =   300
         Width           =   1335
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
         Left            =   780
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
      Begin VB.Label Titulo 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   31
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Nota de Mostrador:"
         Height          =   195
         Index           =   1
         Left            =   2580
         TabIndex        =   5
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   2895
      Left            =   60
      TabIndex        =   3
      Top             =   1740
      Width           =   9315
      Begin VB.Label LFechaLimite 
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
         Left            =   4680
         TabIndex        =   29
         Top             =   1860
         Width           =   4515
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
         Left            =   1500
         TabIndex        =   27
         Top             =   2400
         Width           =   1815
      End
      Begin VB.Label LVendedor 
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
         Height          =   495
         Left            =   4680
         TabIndex        =   25
         Top             =   960
         Width           =   4515
      End
      Begin VB.Label LVoucher 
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
         Left            =   1500
         TabIndex        =   23
         Top             =   2040
         Width           =   1815
      End
      Begin VB.Label LDescuento 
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
         Left            =   1500
         TabIndex        =   21
         Top             =   1680
         Width           =   1815
      End
      Begin VB.Label LUsuario 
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
         Left            =   4680
         TabIndex        =   19
         Top             =   1500
         Width           =   4515
      End
      Begin VB.Label LFecha 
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
         TabIndex        =   17
         Top             =   600
         Width           =   2355
      End
      Begin VB.Label LSubTotal 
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
         Left            =   1500
         TabIndex        =   15
         Top             =   1320
         Width           =   1815
      End
      Begin VB.Label LModo 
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
         Left            =   4680
         TabIndex        =   14
         Top             =   600
         Width           =   1395
      End
      Begin VB.Label LFolioNota 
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
         TabIndex        =   13
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label Label9 
         Caption         =   "Modo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   3480
         TabIndex        =   12
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Folio Nota:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   11
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label LTipoVenta 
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
         TabIndex        =   9
         Top             =   600
         Width           =   1815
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
         Left            =   1500
         TabIndex        =   7
         Top             =   240
         Width           =   7695
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "Tipo Venta:"
         Height          =   195
         Left            =   120
         TabIndex        =   10
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "SubTotal:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   16
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   6240
         TabIndex        =   18
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   3480
         TabIndex        =   20
         Top             =   1560
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión Voucher:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   24
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Descuento:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   22
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Total:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   26
         Top             =   2460
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Vendedor:"
         Height          =   195
         Index           =   10
         Left            =   3480
         TabIndex        =   28
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Límite:"
         Height          =   195
         Index           =   2
         Left            =   3480
         TabIndex        =   30
         Top             =   1920
         Width           =   2595
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   9435
      _ExtentX        =   16642
      _ExtentY        =   1588
      ButtonWidth     =   3757
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "           F6 Confirmar           "
            Object.ToolTipText     =   "Re-Impresión de Nota de Mostrador"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   21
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
      Top             =   5040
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
            Picture         =   "SisCasaEmpeño0210050306.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":0EEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":1208
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":1522
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":183C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":1B56
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":1E70
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":24A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":2D7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":3098
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":3972
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":3C8C
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":4566
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":4880
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":4B9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":4EB4
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":51CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":54E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":5802
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":5C54
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050306.frx":652E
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
Attribute VB_Name = "MEUtileriasVentasElectronicosReimpresionNota"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'**************************************************************************************************************
'
'   FORMA       : MEUtileriasVentasElectronicosReimpresionNota
'   ARCHIVO     : SisCasaEmpeño0210050306.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: UTILERIAS: VENTA DE ELECTRONICOS: REIMPRESION DE NOTAS DE MOSTRADOR
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'**************************************************************************************************************
Option Explicit
Dim VBolsa As Double
Dim VFecha As String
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
       If Index = 0 Then
          KeyAscii = 0
          '----- Valido que exista la Nota de Mostrador
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEVentasElectronicosGeneralMostrador WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "FolioRemision = " & Val(Campo(0).Text) & " AND " & _
                                                                            "Estatus = 'A' AND " & _
                                                                            "FechaMovimiento = '" & Format(Fecha(0).Text, "yyyymmdd") & "'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             Mensaje "El Número de la Nota de Mostrador NO Existe o esta Terminada en estos momentos"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego valores de la Nota de Mostrador
             LCliente.Caption = IIf(IsNull(D1!Cliente), "", D1!Cliente)
             LTipoVenta.Caption = IIf(IsNull(D1!TipoVenta), "", IIf(D1!TipoVenta = "T", "TOTAL", "SEPARADO"))
             LModo.Caption = IIf(IsNull(D1!Modo), "", DameModoPago(D1!Modo))
             LFecha.Caption = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             LFolioNota.Caption = IIf(IsNull(D1!FolioNota), "0", Trim(D1!FolioNota))
             LSubTotal.Caption = IIf(IsNull(D1!SubTotal), "$0.00", Format(D1!SubTotal, "$##,###,##0.00"))
             LDescuento.Caption = IIf(IsNull(D1!Descuento), "$0.00", Format(D1!Descuento, "$##,###,##0.00"))
             LVoucher.Caption = Format(IIf(IsNull(D1!ComisionVoucher), 0, D1!ComisionVoucher) + IIf(IsNull(D1!ComisionDebito), 0, D1!ComisionDebito), "$##,###,##0.00")
             LTotal.Caption = IIf(IsNull(D1!TotalPagar), "$0.00", Format(D1!TotalPagar, "$##,###,##0.00"))
             LVendedor.Caption = IIf(IsNull(D1!DNoVendedor), "", DameNombreVendedor(D1!DNoVendedor))
             LUsuario.Caption = DameUsuario(D1!NoUsuario)
             LFechaLimite.Caption = IIf(IsNull(D1!FechaLimite), "", Format(Mid(D1!FechaLimite, 7, 2) + "/" + Mid(D1!FechaLimite, 5, 2) + "/" + Mid(D1!FechaLimite, 1, 4), "dd-mmm-yyyy"))
             VBolsa = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             VFecha = IIf(IsNull(D1!FechaMovimiento), FechaSISTEMA, Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4))
             '----- Establezco Controles
             Fecha(0).Enabled = False
             Campo(0).Enabled = False
             CatFechas(0).Enabled = False
             Campo(0).BackColor = WHITE
             Fecha(0).BackColor = WHITE
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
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
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido si el Sistema esta configurado para Tickets
                If ConTICKET = "NO" Then
                   Mensaje "El Sistema de Casas de Empeño SICAE no está" & Salto & _
                           "configurado para imprimir Tickets" & Salto & Salto & _
                           "Intente más Tarde"
                   Limpiar
                   Fecha(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se tecleo el Folio de la Nota de Mostrador
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Nota de Mostrador"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Reimpresión de la Nota de Mostrador
                If Siono("Desea Reimprimir la Nota de Mostrador ?") = True Then
                   Screen.MousePointer = 11
                   '----- Reimpresión de la Nota de Mostrador
                   ImprimeTicketMostrador Val(Campo(0).Text)
                   '----- Despliego Mensaje de Final
                   Mensaje "Reimpresión de la Nota de Mostrador realizada con Exito"
                   Screen.MousePointer = 0
                End If
                '----- Limpio Campos
                Limpiar
                Fecha(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Fecha(0).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Reimpresión de Notas de Mostrador
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LCliente.Caption = ""
    LTipoVenta.Caption = ""
    LModo.Caption = ""
    LFecha.Caption = ""
    LFolioNota.Caption = ""
    LSubTotal.Caption = ""
    LDescuento.Caption = ""
    LVoucher.Caption = ""
    LTotal.Caption = ""
    LVendedor.Caption = ""
    LUsuario.Caption = ""
    LFechaLimite.Caption = ""
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Campo(0).Text = ""
    Campo(0).Enabled = True
    Fecha(0).Enabled = True
    CatFechas(0).Enabled = True
End Sub
Private Sub ImprimeTicketMostrador(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Imprimo Encabezado del Ticket
    Printer.FontName = "Courier New"
    Printer.FontSize = 10
    Printer.FontBold = True
    Printer.Print TicketElectronicosGLOBAL
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("P V ELECTRONICOS", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("NOTA DE MOSTRADOR", 20)
    Printer.Print " ===================="
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print AjustaCentro(Format(VFecha, "dd-mmm-yyyy"), 16)
    Printer.Print AjustaCentro("NUMERO " & F, 16)
    Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("Folio de Nota: " + Format(VFecha, "yymmdd") + Format(F, "000"), 30)
    If VBolsa <> 0 Then
       Printer.Print AjustaCentro("No. Bolsa: " & VBolsa, 30)
    End If
    Printer.FontSize = 14
    Printer.Print AjustaCentro("TOTAL A PAGAR", 20)
    Printer.Print " " + AjustaCentro(LTotal.Caption, 20)
    Printer.FontSize = 10
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
