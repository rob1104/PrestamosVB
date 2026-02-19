VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBReportesDiariosRefrendosDeposito 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Diarios: Relación de Refrendos para Depósito"
   ClientHeight    =   2220
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9540
   Icon            =   "SisCasaEmpeño0208020111.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   9540
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Height          =   855
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   9435
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   2580
         Picture         =   "SisCasaEmpeño0208020111.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   1
         Left            =   5280
         Picture         =   "SisCasaEmpeño0208020111.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   300
         Width           =   315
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
         Left            =   1320
         TabIndex        =   5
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
         Index           =   1
         Left            =   4020
         TabIndex        =   6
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
      Begin VB.Label LFecha 
         Caption         =   "Fecha Inicial:"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   1155
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha Final:"
         Height          =   195
         Index           =   1
         Left            =   3060
         TabIndex        =   7
         Top             =   360
         Width           =   1155
      End
   End
   Begin VB.PictureBox Avance 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   60
      ScaleHeight     =   315
      ScaleWidth      =   9375
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   1800
      Width           =   9435
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9540
      _ExtentX        =   16828
      _ExtentY        =   1535
      ButtonWidth     =   3254
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   2520
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020111.frx":36BC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Imprimir 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBReportesDiariosRefrendosDeposito"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesDiariosRefrendosDeposito
'   ARCHIVO     : SisCasaEmpeño0208020111.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: DIARIOS: RELACION DE REFRENDOS PARA DEPOSITO
'   FECHA INICIO: 04-MAY-2011
'   FECHA U.MOD.: 28-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VAjusteFinal As Double
Dim VCapitalRecuperado As Double
Dim VInteresAlmacenaje As Double
Dim VInteresAdministracion As Double
Dim VInteresCustodia As Double
Dim VInteresInteresDividido As Double
Dim VInteresIvaInteres As Double
Dim VInteres As Double
Dim VTotal As Double
Dim LBonificacion As String
Dim VBonificacion As Double
Dim PBonificacion As Double
Dim VAjuste As Double
Dim VBInteresAlmacenaje As Double
Dim VBInteresAdministracion As Double
Dim VBInteresCustodia As Double
Dim VBInteresInteresDividido As Double
Dim VBInteresIvaInteres As Double
Dim VFecha As String
Dim VNuevoInteres As Double
Dim VDiferencia1 As Double
Dim VDiferencia2 As Double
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
    '----- Pongo Default de Fechas
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Fecha(1).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Valido Fechas de Selección
    If CDate(Fecha(1).Text) < CDate(Fecha(0).Text) Then
       MensajeError "Rango de Fechas Inválido"
       Fecha(0).SetFocus
       Exit Sub
    End If
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Fecha(0).Enabled = False
    Fecha(1).Enabled = False
    CatFechas(0).Enabled = False
    CatFechas(1).Enabled = False
    Fecha(0).BackColor = WHITE
    Fecha(1).BackColor = WHITE
    DoEvents
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM ReporteDepositosBUFFER")
    '*************************************************************
    '*                                                           *
    '*     R E F R E N D O S      T R A D I C I O N A L E S      *
    '*                                                           *
    '*************************************************************
    Set D1 = New ADODB.Recordset
    If PlataformaDATOS = "ACCESS" Then
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
                    "SICAEMovimientosCaja.Importe,SICAEMovimientosCaja.TipoMovimiento, SICAEBoletas.Almacenaje, SICAEBoletas.Administracion, " & _
                    "SICAEBoletas.Custodia, SICAEBoletas.InteresDividido, SICAEBoletas.IvaInteres, SICAEBoletas.Prestamo, SICAEBoletas.FechaBoleta " & _
             "FROM (SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo) " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3) AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    Else
       Sql = "SELECT SICAEMovimientosCaja.NoSucursal, SICAEMovimientosCaja.Folio, SICAEMovimientosCaja.NoPago, SICAEMovimientosCaja.FechaMovimiento, " & _
                    "SICAEMovimientosCaja.NoUsuario, SICAEMovimientosCaja.Estatus AS EstatusPago, SICAEBoletasTradicional.Capital, " & _
                    "SICAEBoletasTradicional.Interes, SICAEBoletasTradicional.Estatus AS EstatusBoleta, SICAEBoletas.NoCategoria, " & _
                    "SICAEBoletas.NoCliente, SICAEBoletas.TipoPrestamo, SICAEMovimientosCaja.HoraMovimiento, SICAEMovimientosCaja.Caja, " & _
"case SICAEBoletasTradicional.Estatus when 'AC' then SICAEBoletasTradicional.Interes else SICAEMovimientosCaja.Importe end AS Importe," & _
                    "SICAEMovimientosCaja.TipoMovimiento," & _
"case SICAEBoletasTradicional.Estatus when 'AC' then SICAEBoletasTradicional.Almacenaje else SICAEBoletas.Almacenaje end AS Almacenaje," & _
"case SICAEBoletasTradicional.Estatus when 'AC' then SICAEBoletasTradicional.Administracion else SICAEBoletas.Administracion end AS Administracion," & _
"case SICAEBoletasTradicional.Estatus when 'AC' then SICAEBoletasTradicional.Custodia else SICAEBoletas.Custodia end AS Custodia," & _
"case SICAEBoletasTradicional.Estatus when 'AC' then SICAEBoletasTradicional.InteresDividido else SICAEBoletas.InteresDividido end AS InteresDividido," & _
"case SICAEBoletasTradicional.Estatus when 'AC' then SICAEBoletasTradicional.IvaInteres else SICAEBoletas.IvaInteres end AS IvaInteres," & _
"case SICAEBoletasTradicional.Estatus when 'AC' then SICAEBoletasTradicional.Capital else SICAEBoletas.Prestamo end AS Prestamo," & _
                    "SICAEBoletas.FechaBoleta " & _
             "FROM SICAEMovimientosCaja " & _
             "INNER JOIN SICAEBoletasTradicional ON SICAEMovimientosCaja.NoSucursal = SICAEBoletasTradicional.NoSucursal AND " & _
                                                   "SICAEMovimientosCaja.Folio = SICAEBoletasTradicional.Folio AND " & _
                                                   "SICAEMovimientosCaja.NoPago = SICAEBoletasTradicional.Refrendo " & _
             "INNER JOIN SICAEBoletas ON SICAEMovimientosCaja.NoSucursal = SICAEBoletas.NoSucursal AND " & _
                                        "SICAEMovimientosCaja.Folio = SICAEBoletas.Folio " & _
             "WHERE SICAEMovimientosCaja.NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "SICAEMovimientosCaja.TipoMovimiento IN (3) AND " & _
                   "SICAEMovimientosCaja.Estatus = 'A' AND " & _
                   "SICAEBoletas.TipoPrestamo = 'TR' AND " & _
                  "(SICAEMovimientosCaja.FechaMovimiento >= '" & Format(Fecha(0).Text, "yyyymmdd") & "' AND " & _
                   "SICAEMovimientosCaja.FechaMovimiento <= '" & Format(Fecha(1).Text, "yyyymmdd") & "')"
    End If
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       Avance.Cls
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "REFRENDOS TRADICIONAL  ", Avance, Contador / Registros, True
             '----- Determino Posible Bonificación
             LBonificacion = ""
             If D1!TipoMovimiento = 3 Then
                LBonificacion = "GENERACION AUTOMATICA BONIFICACION POR REFRENDO"
             End If
             '----- Verifico si Hay Bonificación
             VBonificacion = DameBonificacionesTradicional(NoSucursalGLOBAL, D1!folio, D1!FechaMovimiento, "TR", LBonificacion)
             '----- Caclulo Total
             If VBonificacion = 0 Then
                '----- SIN BONIFICACION
                VInteresAlmacenaje = D1!Almacenaje
                VInteresAdministracion = D1!Administracion
                VInteresCustodia = D1!Custodia
                VInteresInteresDividido = D1!InteresDividido
                VInteresIvaInteres = D1!IvaInteres
             Else
                '----- CON BONIFICACION
                PBonificacion = Val(Format((VBonificacion / (D1!Administracion + D1!Custodia + D1!InteresDividido + D1!IvaInteres)), "000000000000000.00"))
                VBInteresAdministracion = Val(Format(D1!Administracion * PBonificacion, "000000000000000.00"))
                VBInteresCustodia = Val(Format(D1!Custodia * PBonificacion, "000000000000000.00"))
                VBInteresInteresDividido = Val(Format(D1!InteresDividido * PBonificacion, "000000000000000.00"))
                VBInteresIvaInteres = Val(Format(D1!IvaInteres * PBonificacion, "000000000000000.00"))
                '----- Ajusto CENTAVOS
                VAjuste = Val(Format(Val(Format(VBInteresAdministracion + VBInteresCustodia + VBInteresInteresDividido + VBInteresIvaInteres, "000000000000000.00")) - _
                          Val(Format(VBonificacion, "000000000000000.00")), "000000000000000.00"))
                VBInteresInteresDividido = VBInteresInteresDividido - VAjuste
                '----- Resto Bonificación
                VInteresAlmacenaje = Val(Format(D1!Almacenaje, "000000000000000.00"))
                VInteresAdministracion = Val(Format(D1!Administracion - VBInteresAdministracion, "000000000000000.00"))
                VInteresCustodia = Val(Format(D1!Custodia - VBInteresCustodia, "000000000000000.00"))
                VInteresInteresDividido = Val(Format(D1!InteresDividido - VBInteresInteresDividido, "000000000000000.00"))
                VInteresIvaInteres = Val(Format(D1!IvaInteres - VBInteresIvaInteres, "000000000000000.00"))
             End If
             '----- Calculo Pago Total
             VTotal = D1!Prestamo + VInteresAlmacenaje + VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
             '----- Caclulo Interes + IVA
             VInteres = VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres
             '----- Determino Fecha
             VFecha = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
             '----- Verifico Fecha de Boleta para cambiar Interes al 16%
             If Val(D1!FechaBoleta) <= 20131231 Then
                '----- Cambio Interes al 16%
                VNuevoInteres = Val(Format((VTotal - (D1!Prestamo + VInteresAlmacenaje)) / 1.16, "00000000000000.00"))
                VInteresAdministracion = Val(Format(VNuevoInteres * 0.25, "00000000000000.00"))
                VInteresCustodia = Val(Format(VNuevoInteres * 0.3, "00000000000000.00"))
                VInteresInteresDividido = Val(Format(VNuevoInteres * 0.45, "00000000000000.00"))
                VInteresIvaInteres = Val(Format((VInteresAdministracion + VInteresCustodia + VInteresInteresDividido) * 0.16, "00000000000000.00"))
                VInteres = Val(Format(VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres, "00000000000000.00"))
                VDiferencia1 = Val(Format(VTotal - (D1!Prestamo + VInteresAlmacenaje), "00000000000000.00"))
                VDiferencia2 = Val(Format(VInteres - VDiferencia1, "00000000000000.00"))
                VInteresIvaInteres = Val(Format(VInteresIvaInteres - VDiferencia2, "00000000000000.00"))
                VInteres = Val(Format(VInteres - VDiferencia2, "00000000000000.00"))
             End If
             '----- Inserto Pagos
             Sql = "INSERT INTO ReporteDepositosBUFFER(Folio, NoPago, Capital, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, Interes, Total, Fecha, DFecha) " & _
                   "VALUES(" & D1!folio & ", " & D1!NoPago & ", " & D1!Prestamo & ", " & VInteresAlmacenaje & ", " & VInteresAdministracion & ", " & VInteresCustodia & ", " & _
                   VInteresInteresDividido & ", " & VInteresIvaInteres & ", " & VInteres & ", " & VTotal & ", '" & D1!FechaMovimiento & "', '" & VFecha & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM ReporteDepositosBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Relación de Refrendos para Depósito
       Screen.MousePointer = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 8
       VCRReporte = "Sicae0208020111.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "RELACION DE REFRENDOS PARA DEPOSITO"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "FechaMovimiento": CRParametros(8) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: RELACION DE REFRENDOS PARA DEPOSITO"
       MBReporteGeneral.Show 1
    Else
       MensajeError "No hay Datos para Imprimir"
    End If
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    Fecha(0).Enabled = True
    Fecha(1).Enabled = True
    CatFechas(0).Enabled = True
    CatFechas(1).Enabled = True
    SwSALIR = 0
    Fecha(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Imprimir Reporte
                Mnu_Opciones_Imprimir_Click
           Case Is = 2  '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
