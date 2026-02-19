VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasFlujoCancelacionGastosComprobar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Flujo de Caja: Cancelación de Gastos por Comprobar"
   ClientHeight    =   6705
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010407.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6705
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   6
      Top             =   900
      Width           =   8775
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1920
         TabIndex        =   0
         Top             =   300
         Width           =   1335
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
         Left            =   4020
         TabIndex        =   21
         Top             =   300
         Width           =   4635
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Gasto General:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   7
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   3420
         TabIndex        =   22
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   4935
      Left            =   60
      TabIndex        =   5
      Top             =   1740
      Width           =   8775
      Begin VB.ComboBox Caja 
         Height          =   315
         Left            =   1740
         TabIndex        =   4
         Top             =   4260
         Width           =   4335
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1740
         TabIndex        =   2
         Top             =   3900
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   3300
         TabIndex        =   3
         Top             =   3900
         Width           =   4935
      End
      Begin VB.ComboBox TipoGasto 
         Height          =   315
         Left            =   1740
         TabIndex        =   1
         Top             =   3540
         Width           =   6495
      End
      Begin VB.Label Label4 
         Caption         =   "Caja:"
         Height          =   195
         Left            =   480
         TabIndex        =   31
         Top             =   4320
         Width           =   1635
      End
      Begin VB.Label Label9 
         Caption         =   "Adicional:"
         Height          =   195
         Index           =   2
         Left            =   480
         TabIndex        =   30
         Top             =   3960
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Concepto Flujo:"
         Height          =   195
         Index           =   0
         Left            =   480
         TabIndex        =   29
         Top             =   3600
         Width           =   1635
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
         Left            =   6660
         TabIndex        =   27
         Top             =   1380
         Width           =   1995
      End
      Begin VB.Label LValor01 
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
         Left            =   1320
         TabIndex        =   25
         Top             =   2820
         Width           =   1695
      End
      Begin VB.Label LAutorizado 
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
         Left            =   1320
         TabIndex        =   23
         Top             =   2460
         Width           =   7335
      End
      Begin VB.Label LEntregado 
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
         Left            =   1320
         TabIndex        =   19
         Top             =   2100
         Width           =   7335
      End
      Begin VB.Label LRecibido 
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
         Left            =   1320
         TabIndex        =   17
         Top             =   1740
         Width           =   7335
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   1395
         Left            =   300
         Top             =   3360
         Width           =   8175
      End
      Begin VB.Label LNombre01 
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
         Left            =   3120
         TabIndex        =   16
         Top             =   2820
         Width           =   5535
      End
      Begin VB.Label LImporte 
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
         Left            =   1320
         TabIndex        =   14
         Top             =   1380
         Width           =   1695
      End
      Begin VB.Label LGastoPorComprobar 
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
         Left            =   3120
         TabIndex        =   13
         Top             =   1380
         Width           =   2715
      End
      Begin VB.Label LTipoGasto 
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
         Left            =   1320
         TabIndex        =   11
         Top             =   240
         Width           =   7335
      End
      Begin VB.Label LConcepto 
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
         Height          =   735
         Left            =   1320
         TabIndex        =   9
         Top             =   600
         Width           =   7335
      End
      Begin VB.Label Label9 
         Caption         =   "Observación:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Concepto Flujo:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Importe:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   15
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Entregado Por:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   20
         Top             =   2160
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Recibido Por:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   18
         Top             =   1800
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Autorizado Por:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   24
         Top             =   2520
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Adicional:"
         Height          =   195
         Index           =   10
         Left            =   120
         TabIndex        =   26
         Top             =   2880
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   1
         Left            =   6000
         TabIndex        =   28
         Top             =   1440
         Width           =   1635
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Cancelación de Gastos por Comprobar"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   7080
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
            Picture         =   "SisCasaEmpeño0208010407.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":5484
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":58D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010407.frx":61B0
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
Attribute VB_Name = "MBUtileriasFlujoCancelacionGastosComprobar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************************************
'
'   FORMA       : MBUtileriasFlujoCancelacionGastosComprobar
'   ARCHIVO     : SisCasaEmpeño0208010407.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: FLUJO DE CAJA: CANCELACION DE GASTOS POR COMPROBAR
'   FECHA INICIO: 03-MAR-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'****************************************************************************************************
Option Explicit
Dim FolioSiguiente As Long
Dim CLetras As String
Dim FechaPROCESO As String
Private Sub Caja_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Caja_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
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
       If Index = 0 Then
          KeyAscii = 0
          '----- Valido que exista el Gasto General
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "FolioGasto = " & Val(Campo(0).Text) & " AND " & _
                                                         "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Folio del Gasto General a Comprobar NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Valido si es un Gasto por Comprobar
             If D1!GastoPorComprobar <> 1 Then
                MensajeError "El Gasto General NO es un Gasto por Comprobar"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Cargo Datos del Gasto por Comprobar
             LTipoGasto.Caption = IIf(IsNull(D1!NoConcepto), "", DameConceptoFlujoCaja(D1!NoConcepto))
             LConcepto.Caption = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
             LImporte.Caption = IIf(IsNull(D1!Importe), "$0.00", Format(D1!Importe, "$###,##0.00"))
             LFecha.Caption = IIf(IsNull(D1!FechaGasto), "", Format(Mid(D1!FechaGasto, 7, 2) + "/" + Mid(D1!FechaGasto, 5, 2) + "/" + Mid(D1!FechaGasto, 1, 4), "dd-mmm-yyyy"))
             LRecibido.Caption = IIf(IsNull(D1!Recibido), "", Trim(D1!Recibido))
             LEntregado.Caption = IIf(IsNull(D1!Entregado), "", Trim(D1!Entregado))
             LAutorizado.Caption = IIf(IsNull(D1!Autorizo), "", Trim(D1!Autorizo))
             LValor01.Caption = IIf(IsNull(D1!Valor01), "", Trim(D1!Valor01))
             LNombre01.Caption = IIf(IsNull(D1!Nombre01), "", Trim(D1!Nombre01))
             LGastoPorComprobar.Caption = IIf(IsNull(D1!GastoPorComprobar), "", IIf(D1!GastoPorComprobar = 1, "GASTO POR COMPROBAR", "GASTO NORMAL"))
             '----- Establezco Controles
             Campo(0).Enabled = False
             TipoGasto.Enabled = True
             Campo(1).Enabled = True
             Campo(2).Enabled = True
             Caja.Enabled = True
             TipoGasto.Text = LTipoGasto.Caption
             Campo(1).Text = LValor01.Caption
             Campo(2).Text = LNombre01.Caption
             Campo(0).BackColor = WHITE
             TipoGasto.SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Activate()
    '----- Valido si hay Conceptos Capturados
    If Vacio(TipoGasto.Text) = "S" Then
       Mensaje "NO puede haber Gastos Generales si no existe al menos" & Salto & _
               "un Concepto de Flujo de Caja dado de Alta"
       Unload Me
       Exit Sub
    End If
    '----- Valido si hay Cajas Capturadas
    If Vacio(Caja.Text) = "S" Then
       Mensaje "NO puede haber Gastos Generales si no existe al menos" & Salto & _
               "una Caja dada de Alta"
       Unload Me
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Proceso
    FechaPROCESO = FechaSISTEMA
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
    '----- Cargo Conceptos
    CargoConceptos
    '----- Cargo Cajas
    CargoCajas
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 20
    Campo(2).MaxLength = 60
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
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido Fecha Cerrada
                If ValidaCierre(Format(FechaPROCESO, "yyyymmdd")) = "SI" Then
                   MensajeError "Fecha CERRADA, Movimiento NO Procede"
                   Limpiar
                   TipoGasto.SetFocus
                   Exit Sub
                End If
                '----- Establezco Colores
                Campo(1).BackColor = WHITE
                Campo(2).BackColor = WHITE
                '----- Verifico si se tecleo el Folio del Gasto General
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio del Gasto General"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se dio Enter al Folio
                If Vacio(LConcepto.Caption) = "S" Then
                   MensajeError "Favor de Teclear el Número de Folio del Gasto General"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para Cancelar Gastos por Comprobar
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización Cancelación de Gasto por Comprobar"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Cancelar Gastos por Comprobar"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Cancelación del Gasto por Comprobar
                If Siono("Desea Cancelar el Gasto por Comprobar ?") = True Then
                   Screen.MousePointer = 11
                   '----- Valido Nulos
                   If Vacio(Campo(1).Text) = "S" Then Campo(1).Text = " "
                   If Vacio(Campo(2).Text) = "S" Then Campo(2).Text = " "
                   '----- Cancelo el Gasto por Comprobar
                   Sql = "UPDATE SICAEGastosGenerales SET Estatus = 'C', " & _
                                                         "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                         "MotivoCancelacion = 'CANCELACION DE GASTO POR COMPROBAR', " & _
                                                         "FechaCancelacion = '" & Format(FechaPROCESO, "yyyymmdd") & "', " & _
                                                         "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "FolioGasto = " & Val(Campo(0).Text) & " AND " & _
                                                               "Estatus = 'A'"
                   SCONEXION.Execute (Sql)
                   '----- Guardo Gasto General Nuevo
                   FolioSiguiente = DameFolioGastoGenetal(NoSucursalGLOBAL)
                   Sql = "INSERT INTO SICAEGastosGenerales(NoSucursal, FolioGasto, FechaGasto, HoraGasto, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, GastoPorComprobar, FolioGXC, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioEntrada) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaPROCESO, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', '" & LConcepto.Caption & "', " & Val(Format(LImporte.Caption, "0000000000000.00")) & ", '" & LRecibido.Caption & "', '" & LEntregado.Caption & "', '" & LAutorizado.Caption & "', " & DameNumeroConceptoFlujoCaja(TipoGasto.Text, "GASTO") & ", '" & Campo(1).Text & "', '" & Campo(2).Text & "', 0, " & Val(Campo(0).Text) & ", 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & DameNumeroCaja(Caja.Text) & ", 'NO', 0)"
                   SCONEXION.Execute (Sql)
                   '----- Imprimo el Nuevo Gasto General
                   If ConTICKET = "SI" Then
                      ImprimeTicketGastoGeneral FolioSiguiente
                   End If
                   '----- Captura Denominación de BILLETE / MONEDA
                   Screen.MousePointer = 0
                   CantidadImportePASO = Val(Format(LImporte.Caption, "0000000000000.00"))
                   MensajePASO = "SI"
                   CambioPASO = 0
                   NoCajaPASO = DameNumeroCaja(Caja.Text)
                   ProvienePASO = "GASTOS GENERALES"
                   TipoPASO = "SALIDA"
                   SignoPASO = "-"
                   FolioMovimientoPASO = FolioSiguiente
                   PagoPASO = 0
                   MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & DameNumeroCaja(Caja.Text)
                   MBCapturaDenominacion.LImporte.Caption = Format(Val(Format(LImporte.Caption, "0000000000000.00")), "$###,###,##0.00")
                   MBCapturaDenominacion.Show 1
                   DoEvents
                End If
                '----- Limpio Campos
                Limpiar
                TipoGasto.ListIndex = 0
                Campo(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                TipoGasto.ListIndex = 0
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub TipoGsto_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoGasto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Cancelar Gastos por Comprobar
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LTipoGasto.Caption = ""
    LConcepto.Caption = ""
    LImporte.Caption = ""
    LGastoPorComprobar.Caption = ""
    LFecha.Caption = ""
    LRecibido.Caption = ""
    LEntregado.Caption = ""
    LAutorizado.Caption = ""
    LValor01.Caption = ""
    LNombre01.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(2).Text = ""
    Campo(0).Enabled = True
    Campo(1).Enabled = False
    Campo(2).Enabled = False
    TipoGasto.Enabled = False
    Caja.Enabled = False
    FechaPROCESO = FechaSISTEMA
    LFechaPago.Caption = Format(FechaPROCESO, "dddd, mmmm dd yyyy")
    If Vacio(TipoGasto.Text) = "N" Then TipoGasto.ListIndex = 0
    If Vacio(Caja.Text) = "N" Then Caja.ListIndex = 0
End Sub
Private Sub CargoConceptos()
    '----- Cargo Conceptos
    Sql = "SELECT * FROM SICAECatalogoConceptos WHERE Tipo = 'GASTO' ORDER BY Descripcion"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       TipoGasto.Clear
       While Not D1.EOF
             '----- Agrego Concepto
             TipoGasto.AddItem Trim(D1!Descripcion)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       TipoGasto.ListIndex = 0
    End If
End Sub
Private Sub CargoCajas()
    '----- Cargo Cajas
    Sql = "SELECT * FROM SICAECatalogoCajas ORDER BY NombreCaja"
    Set D1 = New ADODB.Recordset
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       Caja.Clear
       While Not D1.EOF
             '----- Agrego Caja
             Caja.AddItem Trim(D1!NombreCaja)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
       Caja.ListIndex = 0
    End If
End Sub
Private Sub ImprimeTicketGastoGeneral(F As Long)
    '----- Cantidad en Letras
    CLetras = Left(MNLetters(Val(Format(LImporte.Caption, "0000000000000.00"))), 120)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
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
    Printer.Print " " + AjustaCentro("GASTO GENERAL", 20)
    Printer.Print " " + "===================="
    Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("CONCEPTO DE FLUJO DE CAJA", 30)
    Printer.Print AjustaCentro(TipoGasto.Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print AjustaCentro("IMPORTE: " + Format(Val(StripString(LImporte.Caption)), "$###,##0.00"), 30)
    Printer.FontSize = 8
    Printer.Print " " + Trim(Mid(CLetras, 1, 35))
    If Val(Len(Mid(CLetras, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 36, 35))
    End If
    If Val(Len(Mid(CLetras, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 71, 35))
    End If
    If Val(Len(Mid(CLetras, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(CLetras, 106, 35))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("NUMERO DE CAJA: " + Caja.Text, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print AjustaCentro("O B S E R V A C I O N", 30)
    Printer.FontSize = 8
    Printer.Print " " + Trim(Mid(LConcepto.Caption, 1, 35))
    If Val(Len(Mid(Campo(0).Text, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(LConcepto.Caption, 36, 35))
    End If
    If Val(Len(Mid(Campo(0).Text, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(LConcepto.Caption, 71, 35))
    End If
    If Val(Len(Mid(Campo(0).Text, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(LConcepto.Caption, 106, 35))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print AjustaCentro("A U T O R I Z O", 30)
    Printer.FontSize = 8
    Printer.Print AjustaCentro(Trim(Mid(LAutorizado.Caption, 1, 35)), 35)
    If Val(Len(Mid(LAutorizado.Caption, 36, 35))) <> 0 Then
       Printer.Print AjustaCentro(Trim(Mid(LAutorizado.Caption, 36, 35)), 35)
    End If
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("RECIBIDO POR", 30)
    Printer.Print " " + AjustaCentro(Left(LRecibido.Caption, 30), 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("ENTREGADO POR", 30)
    Printer.Print " " + AjustaCentro(Left(LEntregado.Caption, 30), 30)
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


