VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MMUtileriasOroPlataReimpresionTickets 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ORO Y PLATA - Opciones: Utilerías: Reimpresión de Tickets"
   ClientHeight    =   3105
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño02120202.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3105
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
         Caption         =   "Folio de Compra:"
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
      Height          =   1395
      Left            =   60
      TabIndex        =   1
      Top             =   1680
      Width           =   8775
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
         Left            =   6840
         TabIndex        =   13
         Top             =   600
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
         Left            =   1140
         TabIndex        =   11
         Top             =   960
         Width           =   4335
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
         Left            =   3720
         TabIndex        =   9
         Top             =   600
         Width           =   1755
      End
      Begin VB.Label LBolsa 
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
         Left            =   1140
         TabIndex        =   7
         Top             =   600
         Width           =   1755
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
         Left            =   1140
         TabIndex        =   5
         Top             =   240
         Width           =   7515
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   180
         TabIndex        =   8
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   3060
         TabIndex        =   10
         Top             =   660
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Usuario:"
         Height          =   195
         Index           =   6
         Left            =   180
         TabIndex        =   12
         Top             =   1020
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Index           =   8
         Left            =   5700
         TabIndex        =   14
         Top             =   660
         Width           =   1875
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
            Object.ToolTipText     =   "Re-Impresión de Tickets de Compras de Monedas"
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
      Left            =   180
      Top             =   3420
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
            Picture         =   "SisCasaEmpeño02120202.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":4EC4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":5316
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120202.frx":5BF0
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
Attribute VB_Name = "MMUtileriasOroPlataReimpresionTickets"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MMUtileriasOroPlataReimpresionTickets
'   ARCHIVO     : SisCasaEmpeño02120202.frm
'   FUNCION     : OPCIONES: ORO Y PLATA: UTILERIAS: REIMPRESION DE TICKETS
'   FECHA INICIO: 01-MAR-2011
'   FECHA U.MOD.: 29-ENE-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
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
          '----- Valido que exista el Folio de Compra de Oro y Plata
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEOroPlataGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                         "Estatus = 'V'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Folio de la Compra NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Despliego valores de la Boleta
             LCliente.Caption = IIf(IsNull(D1!Cliente), "", Trim(D1!Cliente))
             LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
             LFecha.Caption = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             LTotal.Caption = IIf(IsNull(D1!Total), "$0.00", Format(D1!Total, "$##,###,##0.00"))
             LUsuario.Caption = DameUsuario(D1!NoUsuario)
             VFecha = IIf(IsNull(D1!FechaMovimiento), "", D1!FechaMovimiento)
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
                           "Intente más Tarde "
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se tecleo el Folio de la Compra
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Folio de la Compra"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Reimpresión del Ticket de la Compra de Oro y Plata
                If Siono("Desea Reimprimir el Ticket ?") = True Then
                   Screen.MousePointer = 11
                   '----- Reimpresión del Ticket de la Compra de Moneda
                   ImprimeTicketMoneda Val(Campo(0).Text)
                   '----- Despliego Mensaje de Final
                   Mensaje "Reimpresión del Ticket de la Compra realizado con Exito"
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
           Case Is = 1  '----- Reimpresión de Ticket de Compra de Oro y Plata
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
    LBolsa.Caption = ""
    LTotal.Caption = ""
    LFecha.Caption = ""
    LUsuario.Caption = ""
    Campo(0).Text = ""
    Campo(0).Enabled = True
End Sub
Private Sub ImprimeTicketMoneda(F As Long)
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
    Printer.Print " " + AjustaCentro("COMPRA DE", 20)
    Printer.Print " " + AjustaCentro("ORO Y PLATA", 20)
    Printer.Print " ===================="
    Printer.Print " " + AjustaCentro("=== C O P I A ===", 20)
    Printer.FontSize = 18
    Printer.Print AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print " "
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " No. Bolsa: " & LBolsa.Caption
    Printer.Print " "
    Printer.FontSize = 7
    Printer.Print "  GRAMOS       TIPO DE MOENDA      IMPORTE  "
    Printer.Print " -------- ----------------------- ----------"
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEOroPlataDetalle WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Folio = " & F & " " & _
                                                   "ORDER BY Consecutivo"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Imprimo Detalle
             Printer.Print " " + AjustaDer(Format(D1!Gramos, "##0.00"), 8) + " " + AjustaIzq(Trim(DameNombreTipoMoneda(D1!NoTipo)) & " " & D1!Ley, 23) + " " + AjustaDer(Format(D1!Total, "$##,##0.00"), 10)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Printer.Print "                                  ----------"
    Printer.Print "                           TOTAL: " + AjustaDer(LTotal.Caption, 10)
    '----- Pago Recibido
    Printer.FontSize = 10
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(LUsuario.Caption, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " " + AjustaCentro("¡Que tenga un bonito día!", 30)
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub


