VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasCancelacionesEntradas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Cancelaciones: Flujo de Entradas a Caja"
   ClientHeight    =   5985
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8880
   Icon            =   "SisCasaEmpeño0208010606.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5985
   ScaleWidth      =   8880
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   8775
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   2040
         TabIndex        =   0
         Top             =   300
         Width           =   1395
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
         Left            =   4200
         TabIndex        =   18
         Top             =   300
         Width           =   4455
      End
      Begin VB.Label Label1 
         Caption         =   "Folio de Entrada a Caja:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   3600
         TabIndex        =   19
         Top             =   360
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   4275
      Left            =   60
      TabIndex        =   2
      Top             =   1680
      Width           =   8775
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   1
         Left            =   1140
         TabIndex        =   1
         Top             =   3540
         Width           =   7035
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
         Left            =   4440
         TabIndex        =   24
         Top             =   1380
         Width           =   1695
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
         TabIndex        =   22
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
         TabIndex        =   20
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
         TabIndex        =   16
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
         TabIndex        =   14
         Top             =   1740
         Width           =   7335
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   675
         Left            =   300
         Top             =   3360
         Width           =   8175
      End
      Begin VB.Label LMotivo 
         Caption         =   "Motivo:"
         Height          =   195
         Left            =   540
         TabIndex        =   13
         Top             =   3600
         Width           =   2115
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
         TabIndex        =   8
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
         TabIndex        =   6
         Top             =   600
         Width           =   7335
      End
      Begin VB.Label Label9 
         Caption         =   "Observación:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Concepto Flujo:"
         Height          =   195
         Left            =   120
         TabIndex        =   9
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
         TabIndex        =   17
         Top             =   2160
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Recibido Por:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   15
         Top             =   1800
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Autorizado Por:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   21
         Top             =   2520
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Adicional:"
         Height          =   195
         Index           =   10
         Left            =   120
         TabIndex        =   23
         Top             =   2880
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   1
         Left            =   3840
         TabIndex        =   25
         Top             =   1440
         Width           =   1635
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   5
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
            Object.ToolTipText     =   "Cancelación de Entradas a Caja"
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
      Left            =   60
      Top             =   6300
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
            Picture         =   "SisCasaEmpeño0208010606.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":4BAA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":5484
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":58D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010606.frx":61B0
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
Attribute VB_Name = "MBUtileriasCancelacionesEntradas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasCancelacionesEntradas
'   ARCHIVO     : SisCasaEmpeño0208010606.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: CANCELACIONES: ENTRADAS A CAJA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFecha As String
Dim VCaja As Integer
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
          '----- Valido que exista la Entrada a Caja
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "FolioEntrada = " & Val(Campo(0).Text) & " AND " & _
                                                            "Estatus = 'A'"
          D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = True Then
             MensajeError "El Número de Folio de Entrada a Caja NO Existe"
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          Else
             '----- Cargo Datos de la Entrada a Caja
             LTipoGasto.Caption = IIf(IsNull(D1!NoConcepto), "", DameConceptoFlujoCaja(D1!NoConcepto))
             LConcepto.Caption = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
             LImporte.Caption = IIf(IsNull(D1!Importe), "$0.00", Format(D1!Importe, "$###,##0.00"))
             LFecha.Caption = IIf(IsNull(D1!FechaEntrada), "", Format(Mid(D1!FechaEntrada, 7, 2) + "/" + Mid(D1!FechaEntrada, 5, 2) + "/" + Mid(D1!FechaEntrada, 1, 4), "dd-mmm-yyyy"))
             LRecibido.Caption = IIf(IsNull(D1!Recibido), "", Trim(D1!Recibido))
             LEntregado.Caption = IIf(IsNull(D1!Entregado), "", Trim(D1!Entregado))
             LAutorizado.Caption = IIf(IsNull(D1!Autorizo), "", Trim(D1!Autorizo))
             LValor01.Caption = IIf(IsNull(D1!Valor01), "", Trim(D1!Valor01))
             LNombre01.Caption = IIf(IsNull(D1!Nombre01), "", Trim(D1!Nombre01))
             VFecha = IIf(IsNull(D1!FechaEntrada), "", D1!FechaEntrada)
             VCaja = IIf(IsNull(D1!Caja), 0, D1!Caja)
             '----- Valido Cierre Diario
             If ValidaCierre(VFecha) = "SI" Then
                Mensaje "Fecha de Movimiento CERRADA, Cancelación NO Procede"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
             '----- Valido que Fecha de Movimiento sea Hoy
             If Val(VFecha) <> Val(Format(FechaSISTEMA, "yyyymmdd")) Then
                '----- Obtengo Días hacia atrás
                Numero6 = CDate(FechaSISTEMA) - CDate(Mid(VFecha, 7, 2) + "/" + Mid(VFecha, 5, 2) + "/" + Mid(VFecha, 1, 4))
                '----- Solicito Número de Cancelación
                Autorizacion = InputBox("Por Favor solicite el Número de Autorización de Cancelación" & Salto & Salto & "Introduzcalo para Continuar", "Solicitud de Autorización de Cancelación", "")
                '----- Valido si Cancelaron o es menor de la Longitud Definida
                If Len(Trim(Autorizacion)) <> 19 Then
                   Mensaje "Número de Autorización para Cancelación Inválido" & Salto & Salto & _
                           "Por Favor intente de Nuevo"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Obtengo Número de Autorización
                Numero1 = NumeroAutorizacion(ConvierteFecha(Format(FechaSISTEMA, "yyyymmdd")))
                Numero2 = NumeroFolio(Campo(0).Text)
                '----- Dias de Cancelación
                Numero3 = Mid(Autorizacion, 15, 1) + Mid(Autorizacion, 17, 1)
                '----- Número de Sucursal Real
                Numero4 = Format(NoSucursalGLOBAL, "000")
                '----- Número de Sucursal Capturada
                Numero7 = Mid(Autorizacion, 4, 1) + Mid(Autorizacion, 8, 1) + Mid(Autorizacion, 19, 1)
                '----- Número de Folio Capturado
                Numero8 = Mid(Autorizacion, 14, 1) + Mid(Autorizacion, 16, 1) + Mid(Autorizacion, 18, 1) + Mid(Autorizacion, 5, 1) + Mid(Autorizacion, 12, 1)
                Numero5 = Mid(Numero1, 1, 3) + Mid(Numero4, 1, 1) + Mid(Numero2, 4, 1) + "-" + _
                          Mid(Numero1, 4, 3) + Mid(Numero4, 2, 1) + Mid(Numero1, 7, 1) + Mid(Numero2, 5, 1) + "-" + _
                          Mid(Numero2, 1, 1) + Mid(Numero3, 1, 1) + Mid(Numero2, 2, 1) + Mid(Numero3, 2, 1) + Mid(Numero2, 3, 1) + Mid(Numero4, 3, 1)
                '----- Valido Días de Cancelación
                If Numero6 > Val(Numero3) Then
                   Mensaje "La Cantidad de Días para Cancelar es MAYOR que la Autorizada: " & Numero6 & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Número de Sucursal
                If Val(Numero4) <> Val(Numero7) Then
                   Mensaje "Número de Sucursal de Autorización Inválida: " & Val(Numero7) & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Número de Folio
                If Val(Numero2) <> Val(Numero8) Then
                   Mensaje "Número de Folio a Cancelar Inválido" & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido Número de Autorización
                If Trim(Numero5) <> Trim(Autorizacion) Then
                   Mensaje "Número de Autorización Inválido" & Salto & Salto & _
                           "Cancelación NO Procede"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
             End If
             '----- Habilito Motivo de Cancelación de la Entrada a Caja
             Campo(0).Enabled = False
             Campo(1).Enabled = True
             Campo(0).BackColor = WHITE
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 60
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Establezco Colores
                Campo(1).BackColor = WHITE
                '----- Verifico si se tecleo el Folio de la Entrada a Caja
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Entrada a Caja"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico el Motivo de la Cancelación
                If Val(Len(Campo(0).Text)) = 0 Then
                   MensajeError "Favor de Teclear el Motivo de la Cancelación de la Entrada a Caja"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para Cancelar Entradas a Caja
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización Cancelación de Entrada a Caja"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para Cancelar Entradas a Caja"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar la Cancelación de la Entrada a Caja
                If Siono("Desea Cancelar la Entrada a Caja ?") = True Then
                   Screen.MousePointer = 11
                   '----- Cancelo Entrada a Caja
                   Sql = "UPDATE SICAEGastosEntradasCaja SET Estatus = 'C', " & _
                                                            "NoUsuarioCancelacion = " & NoUsuarioAutorizoGLOBAL & ", " & _
                                                            "MotivoCancelacion = '" & Campo(1).Text & "', " & _
                                                            "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                            "HoraCancelacion = '" & DeterminaHoraServidor() & "' " & _
                                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "FolioEntrada = " & Val(Campo(0).Text) & " AND " & _
                                                                  "Estatus = 'A'"
                   SCONEXION.Execute (Sql)
                   '----- Afecto Salida de Billete/Moneda
                   AfectaInventarioBilleteMonedaGENERAL NoSucursalGLOBAL, Val(Campo(0).Text), "ENTRADA", VFecha, VCaja, "ENTRADAS A CAJA", "-", 0
                   '----- Despliego Mensaje de Final
                   Mensaje "Entrada a Caja Cancelada con Exito"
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
           Case Is = 1  '----- Cancelar Entradas a Caja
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
    LFecha.Caption = ""
    LRecibido.Caption = ""
    LEntregado.Caption = ""
    LAutorizado.Caption = ""
    LValor01.Caption = ""
    LNombre01.Caption = ""
    Campo(0).Text = ""
    Campo(1).Text = ""
    Campo(0).Enabled = True
    Campo(1).Enabled = False
End Sub
