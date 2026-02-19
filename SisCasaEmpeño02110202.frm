VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MSUtileriasServiciosReimpresionTickets 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - SERVICIOS - Opciones: Utilerías: Reimpresión de Tickets"
   ClientHeight    =   3540
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño02110202.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3540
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
         Left            =   1500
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
         Left            =   3720
         TabIndex        =   15
         Top             =   300
         Width           =   4935
      End
      Begin VB.Label Label1 
         Caption         =   "Nota de Servicio:"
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
         Left            =   3060
         TabIndex        =   16
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   1815
      Left            =   60
      TabIndex        =   1
      Top             =   1680
      Width           =   8775
      Begin VB.Label LServicio 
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
         Left            =   1200
         TabIndex        =   17
         Top             =   240
         Width           =   7455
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
         Left            =   3300
         TabIndex        =   13
         Top             =   1320
         Width           =   1335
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
         Left            =   5460
         TabIndex        =   11
         Top             =   1320
         Width           =   3195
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
         Left            =   1200
         TabIndex        =   9
         Top             =   1320
         Width           =   1275
      End
      Begin VB.Label LAutorizacion 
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
         Left            =   1200
         TabIndex        =   7
         Top             =   960
         Width           =   7455
      End
      Begin VB.Label LReferencia 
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
         Left            =   1200
         TabIndex        =   5
         Top             =   600
         Width           =   7455
      End
      Begin VB.Label Label9 
         Caption         =   "Referencia"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   6
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "Autorización:"
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   180
         TabIndex        =   10
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   4800
         TabIndex        =   12
         Top             =   1380
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Importe:"
         Height          =   195
         Index           =   8
         Left            =   2640
         TabIndex        =   14
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Servicio:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   18
         Top             =   300
         Width           =   1575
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
            Object.ToolTipText     =   "Cancelación de Compras de Monedas"
            ImageIndex      =   17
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
      Left            =   180
      Top             =   4560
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
            Picture         =   "SisCasaEmpeño02110202.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":4FFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":5316
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02110202.frx":5BF0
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
Attribute VB_Name = "MSUtileriasServiciosReimpresionTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MSUtileriasServiciosReimpresionTickets
'   ARCHIVO     : SisCasaEmpeño02110202.frm
'   FUNCION     : OPCIONES: SERVICIOS: UTILERIAS: REIMPRESION DE TICKETS
'   FECHA INICIO: 02-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VCaja As Integer
Dim VHora As String
Dim VImporte As Double
Dim VComision As Double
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
          '----- Valido que exista la Nota de Servicio
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEPagosServicios WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "NoPago = " & Val(Campo(0).Text) & " AND " & _
                                                        "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Nota de Servicio NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego Valores
             LServicio.Caption = IIf(IsNull(D1!NoServicio), "", DameNombreServicio(D1!NoServicio))
             LReferencia.Caption = IIf(IsNull(D1!Referencia), "", Trim(D1!Referencia))
             LAutorizacion.Caption = IIf(IsNull(D1!Autorizacion), "", Trim(D1!Autorizacion))
             LFecha.Caption = IIf(IsNull(D1!FechaPago), "", Format(Mid(D1!FechaPago, 7, 2) + "/" + Mid(D1!FechaPago, 5, 2) + "/" + Mid(D1!FechaPago, 1, 4), "dd-mmm-yyyy"))
             LTotal.Caption = IIf(IsNull(D1!Total), "$0.00", Format(D1!Total, "$##,###,##0.00"))
             LUsuario.Caption = DameUsuario(D1!NoUsuario)
             VHora = IIf(IsNull(D1!HoraPago), "", Format(D1!HoraPago, "hh:mm ampm"))
             VCaja = IIf(IsNull(D1!Caja), 0, D1!Caja)
             VImporte = IIf(IsNull(D1!Importe), 0, D1!Importe)
             VComision = IIf(IsNull(D1!Comision), 0, D1!Comision)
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
                '----- Establezco Colores
                Campo(1).BackColor = WHITE
                '----- Verifico si se tecleo la Nota de Servicio
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de la Nota de Servicio"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si el Sistema esta configurado para Tickets
                If ConTICKET = "NO" Then
                   Mensaje "El Sistema de Casas de Empeño SICAE no está" & Salto & _
                           "configurado para imprimir Tickets" & Salto & Salto & _
                           "Intente más Tarde "
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Reimpresión del Ticket del Servicio
                If Siono("Desea Reimprimir el Ticket ?") = True Then
                   Screen.MousePointer = 11
                   '----- Reimpresión del Ticket del Servicio
                   ImprimeTicketServicio Val(Campo(0).Text)
                   '----- Despliego Mensaje de Final
                   Mensaje "Reimpresión del Ticket de Servicio realizado con Exito"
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
           Case Is = 1  '----- Reimpresión de Ticket Notas de Servicio
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LServicio.Caption = ""
    LReferencia.Caption = ""
    LAutorizacion.Caption = ""
    LTotal.Caption = ""
    LFecha.Caption = ""
    LUsuario.Caption = ""
    VHora = ""
    VCaja = 0
    Campo(0).Text = ""
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketServicio(F As Long)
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
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("C A P T U R A    D E", 20)
    Printer.Print " " + AjustaCentro("S E R V I C I O S", 20)
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("=== C O P I A ===", 20)
    Printer.FontSize = 18
    Printer.Print AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " Servicio: "
    Printer.Print " " + Left(LServicio.Caption, 30)
    Printer.Print " Referencia: "
    Printer.Print " " + Left(LReferencia.Caption, 30)
    If Vacio(Mid(LReferencia.Caption, 30, 10)) = "N" Then
       Printer.Print " " + Mid(LReferencia.Caption, 30, 10)
    End If
    Printer.Print " Autorización: "
    Printer.Print " " + Left(LAutorizacion.Caption, 30)
    If Vacio(Mid(LAutorizacion.Caption, 30, 10)) = "N" Then
       Printer.Print " " + Mid(LAutorizacion.Caption, 30, 10)
    End If
    Printer.Print " "
    Printer.Print " Importe : " + AjustaDer(Format(VImporte, "$###,##0.00"), 15)
    Printer.Print " Comisión: " + AjustaDer(Format(VComision, "$###,##0.00"), 15)
    Printer.Print " Total   : " + AjustaDer(Format(VImporte + VComision, "$###,##0.00"), 15)
    Printer.Print " "
    Printer.FontSize = 10
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(LUsuario.Caption, 15) + " " + Format(VCaja, "000")
    Printer.Print " FECHA: " + LFecha.Caption + "  " + VHora
    Printer.Print " " + AjustaCentro("¡Que tenga un bonito día!", 30)
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

