VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasReimpresionMovimientosDolares 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Reimpresión de Tickets: Dólares"
   ClientHeight    =   3600
   ClientLeft      =   2580
   ClientTop       =   1200
   ClientWidth     =   8250
   Icon            =   "SisCasaEmpeño0208010702.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   8250
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FBoleta 
      Height          =   1875
      Left            =   60
      TabIndex        =   4
      Top             =   1680
      Width           =   8175
      Begin VB.Label LCaja 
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
         Left            =   5400
         TabIndex        =   19
         Top             =   1020
         Width           =   495
      End
      Begin VB.Label LTipoCambioPromedio 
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
         Left            =   7200
         TabIndex        =   17
         Top             =   1020
         Width           =   855
      End
      Begin VB.Label LEstatus 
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
         Left            =   5400
         TabIndex        =   15
         Top             =   660
         Width           =   2655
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
         Left            =   1500
         TabIndex        =   10
         Top             =   300
         Width           =   3075
      End
      Begin VB.Label LTipoMovimiento 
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
         Top             =   660
         Width           =   3075
      End
      Begin VB.Label LCantidadPesos 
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
         Left            =   1500
         TabIndex        =   7
         Top             =   1380
         Width           =   2415
      End
      Begin VB.Label LCantidadDolares 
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
         Left            =   1500
         TabIndex        =   6
         Top             =   1020
         Width           =   2415
      End
      Begin VB.Label LFecha 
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
         Left            =   5400
         TabIndex        =   5
         Top             =   300
         Width           =   2655
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Tipo Movimiento:"
         Height          =   195
         Left            =   120
         TabIndex        =   12
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Cantidad Pesos:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   1440
         Width           =   1815
      End
      Begin VB.Label Label9 
         Caption         =   "Cantidad Dólares:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   13
         Top             =   1080
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   4740
         TabIndex        =   14
         Top             =   360
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   2
         Left            =   4740
         TabIndex        =   16
         Top             =   720
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Cambio:"
         Height          =   195
         Index           =   3
         Left            =   6000
         TabIndex        =   18
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label9 
         Caption         =   "Caja:"
         Height          =   195
         Index           =   6
         Left            =   4740
         TabIndex        =   20
         Top             =   1080
         Width           =   1875
      End
   End
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   1
      Top             =   900
      Width           =   8175
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   2520
         TabIndex        =   2
         Top             =   300
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Movimiento de Dólares:"
         Height          =   195
         Left            =   180
         TabIndex        =   3
         Top             =   360
         Width           =   2835
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   3840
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
            Picture         =   "SisCasaEmpeño0208010702.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":5D0C
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":697C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":6C96
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":6FB0
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":72CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":75E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":7EBE
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010702.frx":81D8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8250
      _ExtentX        =   14552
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
            Object.ToolTipText     =   "Reimpresión de Tickets de Dólares"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F9 Salir       "
            Object.Tag             =   "Salir"
            ImageIndex      =   17
         EndProperty
      EndProperty
      BorderStyle     =   1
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
Attribute VB_Name = "MBUtileriasReimpresionMovimientosDolares"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasReimpresionMovimientosDolares
'   ARCHIVO     : SisCasaEmpeño0208010702.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: REIMPRESION DE TICKETS: DOLARES
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 06-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VImporteRecibido As Double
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
          '----- Valido que exista el Folio de Dólares
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text)
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Folio de Dólares NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego valores del Folio de Dólares
             LUsuario.Caption = IIf(IsNull(D1!NoUsuario), "", DameUsuario(D1!NoUsuario))
             LFecha.Caption = IIf(IsNull(D1!Fecha), "", Format(Mid(D1!Fecha, 7, 2) + "/" + Mid(D1!Fecha, 5, 2) + "/" + Mid(D1!Fecha, 1, 4), "dd-mmm-yyyy"))
             LTipoMovimiento.Caption = IIf(IsNull(D1!TipoMovimiento), "", IIf(D1!TipoMovimiento = 1, "COMPRA", "VENTA"))
             LCantidadDolares.Caption = IIf(IsNull(D1!CantidadDolares), "$0.00", Format(D1!CantidadDolares, "$##,###,##0.00"))
             LCantidadPesos.Caption = IIf(IsNull(D1!CantidadPesos), "$0.00", Format(D1!CantidadPesos, "$##,###,##0.00"))
             LEstatus.Caption = IIf(IsNull(D1!Estatus), "", IIf(D1!Estatus = "A", "ACTIVO", "CANCELADO"))
             LCaja.Caption = IIf(IsNull(D1!Caja), 0, D1!Caja)
             LTipoCambioPromedio.Caption = IIf(IsNull(D1!TipoCambioPromedio), "$0.00", Format(D1!TipoCambioPromedio, "$##,###,##0.00"))
             VImporteRecibido = IIf(IsNull(D1!ImporteRecibido), 0, D1!ImporteRecibido)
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
    '----- Paramétros de Campos
    Campo(0).MaxLength = 10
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
                '----- Verifico si se tecleo el Folio de Dólares
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico Usuario
                If Vacio(LUsuario.Caption) = "S" Then
                   MensajeError "Usuario Inválido"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la ReImpresión del Ticket de Movimientos de Dólares
                If Siono("Desea Reimprimir el Ticket ?") = True Then
                   Screen.MousePointer = 11
                   '----- ReImpresión del Ticket de Dólares
                   ImprimeTicketDolares Val(Campo(0).Text)
                   '----- Despliego Mensaje de Final
                   Mensaje "ReImpresión del Ticket de Dólares realizado con Exito"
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
           Case Is = 1  '----- ReImpresión de Tickets de Dólares
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Datos
    LUsuario.Caption = ""
    LFecha.Caption = ""
    LTipoMovimiento.Caption = ""
    LCantidadDolares.Caption = ""
    LCantidadPesos.Caption = ""
    LEstatus.Caption = ""
    LCaja.Caption = ""
    LTipoCambioPromedio.Caption = ""
    VImporteRecibido = 0
    Campo(0).Enabled = True
    Campo(0).Text = ""
End Sub
Private Sub ImprimeTicketDolares(F As Long)
    '----- Reimpresión de Tickets de Dólares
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
    If LEstatus = "CANCELADO" Then
       Printer.Print AjustaCentro("CANCELACION DE", 20)
    End If
    If LTipoMovimiento.Caption = "COMPRA" Then
       Printer.Print AjustaCentro("COMPRA DE DOLARES ", 20)
    Else
       Printer.Print AjustaCentro("VENTA DE DOLARES ", 20)
    End If
    Printer.Print AjustaCentro("=== C O P I A ===", 20)
    Printer.FontSize = 18
    Printer.Print AjustaCentro("FOLIO  " & F, 16)
    Printer.FontBold = False: Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print "------------------------------"
    Printer.FontSize = 9
    If LTipoMovimiento.Caption = "COMPRA" Then
       Printer.Print " DOLARES RECIBIDOS: " + AjustaDer(LCantidadDolares.Caption, 11)
       Printer.Print " IMPORTE ENTREGADO: " + AjustaDer(LCantidadPesos.Caption, 11)
       Printer.Print " TIPO DE CAMBIO   : " + AjustaDer(LTipoCambioPromedio.Caption, 11)
    Else
       Printer.Print " CANTIDAD DOLARES: " + AjustaDer(LCantidadDolares.Caption, 11)
       Printer.Print " TIPO DE CAMBIO  : " + AjustaDer(LTipoCambioPromedio.Caption, 11)
    End If
    Printer.FontSize = 10
    Printer.Print "------------------------------"
    If LTipoMovimiento.Caption = "VENTA" Then
       Printer.FontSize = 9
       Printer.Print " TOTAL A PAGAR   : " + AjustaDer(LCantidadPesos.Caption, 11)
       Printer.Print " SU PAGO         : " + AjustaDer(Format(VImporteRecibido, "$###,##0.00"), 11)
       Printer.Print " CAMBIO          : " + AjustaDer(Format(VImporteRecibido - Val(StripString(LCantidadPesos)), "$###,##0.00"), 11)
       Printer.FontSize = 10
       Printer.Print "------------------------------"
    End If
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(LUsuario.Caption, 15) + " " + Format(LCaja.Caption, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
End Sub
