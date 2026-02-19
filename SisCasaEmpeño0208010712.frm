VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasReimpresionGastosGenerales 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Reimpresión de Tickets: Flujo de Gastos Generales"
   ClientHeight    =   5040
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010712.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5040
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   2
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
         TabIndex        =   17
         Top             =   300
         Width           =   4635
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Gasto General:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   3
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   3420
         TabIndex        =   18
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3255
      Left            =   60
      TabIndex        =   1
      Top             =   1740
      Width           =   8775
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
         TabIndex        =   23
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
         TabIndex        =   21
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
         TabIndex        =   19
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
         TabIndex        =   15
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
         TabIndex        =   13
         Top             =   1740
         Width           =   7335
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
         TabIndex        =   12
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
         TabIndex        =   10
         Top             =   1380
         Width           =   2055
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
         Left            =   3480
         TabIndex        =   9
         Top             =   1380
         Width           =   2415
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
         TabIndex        =   7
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
         TabIndex        =   5
         Top             =   600
         Width           =   7335
      End
      Begin VB.Label Label9 
         Caption         =   "Observacion:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Concepto Flujo:"
         Height          =   195
         Left            =   120
         TabIndex        =   8
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Importe:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   11
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Entregado Por:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   16
         Top             =   2160
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Recibido Por:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   14
         Top             =   1800
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Autorizado Por:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   20
         Top             =   2520
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Adicional:"
         Height          =   195
         Index           =   10
         Left            =   120
         TabIndex        =   22
         Top             =   2880
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   1
         Left            =   6000
         TabIndex        =   24
         Top             =   1440
         Width           =   1635
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Reimpresión de Tickets de Gastos Generales"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   21
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   5700
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   21
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":4EC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":51DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":5630
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010712.frx":5F0A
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
Attribute VB_Name = "MBUtileriasReimpresionGastosGenerales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasReimpresionGastosGenerales
'   ARCHIVO     : SisCasaEmpeño0208010712.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: REIMPRESION DE TICKETS: GASTOS GENERALES
'   FECHA INICIO: 03-MAR-2011
'   FECHA U.MOD.: 29-ENE-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim CLetras As String
Dim VCaja As Integer
Dim VUsuario As String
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
             MensajeError "El Número de Folio del Gasto General NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Cargo Datos del Gasto
             LTipoGasto.Caption = IIf(IsNull(D1!NoConcepto), "", DameConceptoFlujoCaja(D1!NoConcepto))
             LConcepto.Caption = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
             LImporte.Caption = IIf(IsNull(D1!Importe), "$0.00", Format(D1!Importe, "$###,##0.00"))
             LFecha.Caption = IIf(IsNull(D1!FechaGasto), "", Format(Mid(D1!FechaGasto, 7, 2) + "/" + Mid(D1!FechaGasto, 5, 2) + "/" + Mid(D1!FechaGasto, 1, 4), "dd-mmm-yyyy"))
             LRecibido.Caption = IIf(IsNull(D1!Recibido), "", Trim(D1!Recibido))
             LEntregado.Caption = IIf(IsNull(D1!Entregado), "", Trim(D1!Entregado))
             LAutorizado.Caption = IIf(IsNull(D1!Autorizo), "", Trim(D1!Autorizo))
             LValor01.Caption = IIf(IsNull(D1!Valor01), "", Trim(D1!Valor01))
             LNombre01.Caption = IIf(IsNull(D1!Nombre01), "", Trim(D1!Nombre01))
             VUsuario = IIf(IsNull(D1!NoUsuario), "", DameUsuario(D1!NoUsuario))
             LGastoPorComprobar.Caption = IIf(IsNull(D1!GastoPorComprobar), "", IIf(D1!GastoPorComprobar = 1, "GASTO x COMP.", "GASTO NORMAL"))
             VCaja = IIf(IsNull(D1!Caja), 0, D1!Caja)
             '----- Establezco Controles
             Campo(0).Enabled = False
             Campo(0).BackColor = WHITE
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
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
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
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se tecleo el Folio
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Reimpresión del Ticket de Gastos Generales
                If Siono("Desea Reimprimir el Ticket ?") = True Then
                   Screen.MousePointer = 11
                   '----- Reimpresión del Ticket de Gastos Generales
                   ImprimeTicketGastoGeneral Val(Campo(0).Text)
                   '----- Despliego Mensaje de Final
                   Mensaje "Reimpresión del Ticket de Gasto General realizado con Exito"
                   Screen.MousePointer = 0
                End If
                '----- Limpio Campos
                Limpiar
                Campo(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Reimpresión de Tickets de Gastos Generales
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
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketGastoGeneral(F As Long)
    '----- Cantidad en Letras
    CLetras = Left(MNLetters(Val(StripString(LImporte.Caption))), 120)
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro("=== C O P I A ===", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print AjustaCentro("CONCEPTO DE FLUJO DE CAJA", 30)
    Printer.Print AjustaCentro(Left(LTipoGasto.Caption, 30), 30)
    If LGastoPorComprobar.Caption = "GASTO x COMP." Then
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
       Printer.Print AjustaCentro("== GASTO POR COMPROBAR ==", 30)
    End If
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print AjustaCentro("NUMERO DE CAJA: " & VCaja, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print AjustaCentro("O B S E R V A C I O N", 30)
    Printer.FontSize = 8
    Printer.Print " " + Trim(Mid(LConcepto.Caption, 1, 35))
    If Val(Len(Mid(LConcepto.Caption, 36, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(LConcepto.Caption, 36, 35))
    End If
    If Val(Len(Mid(LConcepto.Caption, 71, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(LConcepto.Caption, 71, 35))
    End If
    If Val(Len(Mid(LConcepto.Caption, 106, 35))) <> 0 Then
       Printer.Print " " + Trim(Mid(LConcepto.Caption, 106, 35))
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print AjustaCentro("A U T O R I Z O", 30)
    Printer.FontSize = 8
    Printer.Print AjustaCentro(Trim(Mid(LAutorizado.Caption, 1, 35)), 35)
    If Val(Len(Mid(LAutorizado.Caption, 36, 35))) <> 0 Then
       Printer.Print AjustaCentro(Trim(Mid(LAutorizado.Caption, 36, 35)), 35)
    End If
    Printer.FontSize = 10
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
    Printer.Print " CAJA : " + AjustaIzq(VUsuario, 15) + " " + Format(VCaja, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

