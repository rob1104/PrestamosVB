VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBCapturaAbonitos 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura: Abonitos"
   ClientHeight    =   6555
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10050
   Icon            =   "SisCasaEmpeño9959.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6555
   ScaleWidth      =   10050
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   780
      TabIndex        =   1
      Top             =   6120
      Width           =   1875
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   900
      Top             =   7920
      Visible         =   0   'False
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Data1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "SisCasaEmpeño9959.frx":030A
      Height          =   4515
      Left            =   60
      TabIndex        =   0
      Top             =   1500
      Width           =   9975
      _ExtentX        =   17595
      _ExtentY        =   7964
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "Folio"
         Caption         =   "Abonito"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "DFecha"
         Caption         =   "Fecha"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "FolioBoleta"
         Caption         =   "Folio Boleta"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "Aplicado"
         Caption         =   "Aplicado"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "Importe"
         Caption         =   "Importe"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """$""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   2
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         ScrollBars      =   2
         AllowRowSizing  =   0   'False
         Locked          =   -1  'True
         BeginProperty Column00 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   1035.213
         EndProperty
         BeginProperty Column01 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   1379.906
         EndProperty
         BeginProperty Column02 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   1635.024
         EndProperty
         BeginProperty Column03 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   1154.835
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   2204.788
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   10050
      _ExtentX        =   17727
      _ExtentY        =   1535
      ButtonWidth     =   3334
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F1 Captura"
            Object.ToolTipText     =   "Alta"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F2 Aplicar"
            Object.ToolTipText     =   "Baja"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "              F9 Salir              "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   12
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   7680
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
            Picture         =   "SisCasaEmpeño9959.frx":031E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":0BF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":0F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":122C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":1546
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":1860
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":1B7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":1E94
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":21AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":2A88
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":2EDA
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño9959.frx":31F4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label NoAplicado 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   7200
      TabIndex        =   8
      Top             =   6120
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "NO Aplicado:"
      Height          =   255
      Left            =   6000
      TabIndex        =   7
      Top             =   6180
      Width           =   2175
   End
   Begin VB.Label Aplicado 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   3960
      TabIndex        =   6
      Top             =   6120
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Aplicado:"
      Height          =   255
      Left            =   3120
      TabIndex        =   5
      Top             =   6180
      Width           =   2175
   End
   Begin VB.Label LCliente 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   60
      TabIndex        =   4
      Top             =   900
      Width           =   9975
   End
   Begin VB.Label Label4 
      Caption         =   "Importe:"
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   6180
      Width           =   1335
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   1
      Begin VB.Menu Mnu_Opciones_Captura 
         Caption         =   "Captura"
         Shortcut        =   {F1}
      End
      Begin VB.Menu Mnu_Opciones_Aplicar 
         Caption         =   "Aplicar"
         Shortcut        =   {F2}
      End
      Begin VB.Menu Mnu_Opciones_Division 
         Caption         =   "-"
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBCapturaAbonitos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaAbonitos
'   ARCHIVO     : SisCasaEmpeño9959.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE ABONITOS
'   FECHA INICIO: 16-ABR-2011
'   FECHA U.MOD.: 29-ENE-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim FolioSiguiente As Long
Dim VFolio As Long
Dim VFecha As String
Dim VCambio As Double
Dim FolioPago As Long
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
       KeyAscii = 0
       '----- Valido el Abonito en CERO
       If Val(Format(Campo(0).Text, "000000000000.00")) = 0 Then
          Mensaje "NO puede haber Importes en CERO"
          Campo(0).Text = "$0.00"
          Campo(0).Enabled = False
          Refresca
          DataGrid1.SetFocus
          Exit Sub
       Else
          '----- Valido Importe con más de 1 Punto DECIMAL
          If ValidaPuntos(Campo(0).Text) = "SI" Then
             MensajeError "El Importe del ABONITO es Inválido porque tiene más de 1 Punto Decimal"
             Campo(0).BackColor = YELLOW
             Campo(0).SelStart = 0
             Campo(0).SelLength = Len(Campo(0).Text)
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Valido Abonito TRADICIONAL
          If EstatusPASO = "TR" Then
             If Val(Format(Campo(0).Text, "00000000000000.00")) > PrestamoPASO + ComisionPASO Then
                MensajeError "NO se pueden aceptar ABONITOS Mayores que" & Salto & _
                             "El Importe del Préstamo más la Comisión de la Boleta" & Salto & Salto & _
                             Format(PrestamoPASO + ComisionPASO, "$###,###,##0.00")
                Campo(0).Text = "$0.00"
                Campo(0).Enabled = False
                Refresca
                DataGrid1.SetFocus
                Exit Sub
             End If
          End If
          '----- Valido Abonito PAGOS
          If EstatusPASO = "PF" Then
             If Val(Format(Campo(0).Text, "00000000000000.00")) > ComisionPASO Then
                MensajeError "NO se pueden aceptar ABONITOS Mayores que" & Salto & _
                             "El Importe del PAGUITO de la Boleta" + Salto + Salto + _
                             Format(ComisionPASO, "$###,###,##0.00")
                Campo(0).Text = "$0.00"
                Campo(0).Enabled = False
                Refresca
                DataGrid1.SetFocus
                Exit Sub
             End If
          End If
          '----- Guardo Abonito
          If Siono("Están los Datos Correctos ? ") = True Then
             '----- Aceptar el Pago
             CantidadPASO = 0
             MBAceptarPago.LTotal.Caption = Format(Campo(0).Text, "$###,##0.00")
             MBAceptarPago.Show 1
             DoEvents
             If CantidadPASO < Val(Format(Campo(0).Text, "00000000000000.00")) Then
                Mensaje "Importe Recibido MENOR al del Abonito"
                Campo(0).Text = "$0.00"
                Campo(0).Enabled = False
                Refresca
                DataGrid1.SetFocus
                Exit Sub
             End If
             '----- Calculo Cambio
             VCambio = CantidadPASO - Val(Format(Campo(0).Text, "00000000000000.00"))
             '----- Inserto Abonito
             FolioSiguiente = DameFolioSiguienteAbonitos(NoSucursalGLOBAL)
             Sql = "INSERT INTO SICAEAbonitos(NoSucursal, Folio, Fecha, Hora, FolioBoleta, Importe, Aplicado, FechaAplicacion, FechaPendiente)" & _
                   "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', " & FolioPASO & ", " & Val(Format(Campo(0).Text, "00000000000000.00")) & ", 'NO', ' ', ' ')"
             SCONEXION.Execute (Sql)
             '----- Agrego Abonito en BUFFER
             Sql = "INSERT INTO AbonitosBUFFER(Folio, DFecha, FolioBoleta, Importe, Aplicado) " & _
                   "VALUES(" & FolioSiguiente & ", '" & Format(FechaSISTEMA, "dd-mmm-yyyy") & "', " & FolioPASO & ", " & Val(Format(Campo(0).Text, "00000000000000.00")) & ", 'NO')"
             SBUFFER.Execute (Sql)
             '----- Guardo Abonito en Caja
             FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
             Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                   "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & FolioPASO & ", 20, " & Val(Format(Campo(0).Text, "00000000000000.00")) & ", " & Val(Format(Campo(0).Text, "00000000000000.00")) & ", 0, '*', 0, 'A', " & NoUsuarioGLOBAL & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
             SCONEXION.Execute (Sql)
             '----- Cobro el Abonito
             CantidadImportePASO = CantidadPASO
             If VCambio <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
             NoCajaPASO = NumeroCAJA
             ProvienePASO = "ABONITOS"
             TipoPASO = "ENTRADA"
             SignoPASO = "+"
             FolioMovimientoPASO = FolioSiguiente
             PagoPASO = 0
             CambioPASO = 0
             MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
             MBCapturaDenominacion.LImporte.Caption = Format(CantidadPASO, "$###,##0.00")
             MBCapturaDenominacion.Show 1
             DoEvents
             '----- Regreso el CAMBIO
             If VCambio <> 0 Then
                CantidadImportePASO = VCambio
                MensajePASO = "SI"
                NoCajaPASO = NumeroCAJA
                ProvienePASO = "CAMBIO"
                TipoPASO = "SALIDA"
                SignoPASO = "-"
                FolioMovimientoPASO = FolioSiguiente
                PagoPASO = 0
                CambioPASO = 0
                MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                MBCapturaDenominacion.LImporte.Caption = Format(VCambio, "$###,##0.00")
                MBCapturaDenominacion.Show 1
                DoEvents
             End If
             '----- Imprimo el Ticket del Abonito
             If ConTICKET = "SI" Then
                ImprimeTicketAbonito FolioSiguiente, Val(Format(Campo(0).Text, "00000000000000.00")), FolioPASO
             End If
          End If
          Campo(0).Text = "$0.00"
          Campo(0).Enabled = False
          Refresca
          DataGrid1.SetFocus
       End If
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub DataGrid1_GotFocus()
    DataGrid1.BackColor = YELLOW
End Sub
Private Sub DataGrid1_LostFocus()
    DataGrid1.BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Refresco BUFFER
    CargaBuffer
    Refresca
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 14
    Screen.MousePointer = 0
End Sub
Private Sub Mnu_Opciones_Aplicar_Click()
    '----- Aplicar Abonito
    If Datavacio(Data1.Recordset, "") = False Then
       '----- Obtengo Folio
       VFolio = Data1.Recordset!Folio
       '----- Actualizo Aplicado
       If Data1.Recordset!Aplicado = "NO" Then
          Sql = "UPDATE AbonitosBUFFER SET Aplicado = 'SI' WHERE Folio = " & VFolio
       Else
          Sql = "UPDATE AbonitosBUFFER SET Aplicado = 'NO' WHERE Folio = " & VFolio
       End If
       SBUFFER.Execute (Sql)
       Refresca
       DataGrid1.SetFocus
    End If
End Sub
Private Sub Mnu_Opciones_Captura_Click()
    '----- Captura de Abonito
    Campo(0).Text = "$0.00"
    Campo(0).Enabled = True
    Campo(0).SetFocus
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    '----- Valido Aplicado
    If Val(Format(Aplicado.Caption, "00000000000000.00")) <> 0 Then
       '----- Valido Abonito REFRENDO
       If EstatusPASO = "RE" Then
          If Val(Format(Aplicado.Caption, "00000000000000.00")) > ComisionPASO Then
             Mensaje "El Importe a Aplicar es MAYOR que el Importe" & Salto & _
                     "del Refrendo" & Salto & Salto & _
                     Format(ComisionPASO, "$###,###,##0.00")
             DataGrid1.SetFocus
             Exit Sub
          End If
       End If
       '----- Valido Abonito LIQUIDACION
       If EstatusPASO = "LI" Then
          If Val(Format(Aplicado.Caption, "00000000000000.00")) > PrestamoPASO + ComisionPASO Then
             Mensaje "El Importe a Aplicar es MAYOR que el Importe" & Salto & _
                     "de la Liquidación" & Salto & Salto & _
                     Format(PrestamoPASO + ComisionPASO, "$###,###,##0.00")
             DataGrid1.SetFocus
             Exit Sub
          End If
       End If
       '----- Valido Abonito ABONO A CAPITAL
       If EstatusPASO = "AC" Then
          If Val(Format(Aplicado.Caption, "00000000000000.00")) > PrestamoPASO + ComisionPASO Then
             MensajeError "NO se pueden aceptar ABONITOS Mayores que" & Salto & _
                          "El Importe de la Liquidación de la Boleta" & Salto & Salto & _
                          Format(PrestamoPASO + ComisionPASO, "$###,###,##0.00")
             Campo(0).Text = "$0.00"
             Campo(0).Enabled = False
             Refresca
             DataGrid1.SetFocus
             Exit Sub
          End If
       End If
       '----- Valido Abonito PAGOS
       If EstatusPASO = "PF" Then
          If Val(Format(Aplicado.Caption, "00000000000000.00")) > PrestamoPASO Then
             MensajeError "NO se pueden aceptar ABONITOS Mayores que" & Salto & _
                          "El Importe del PAGUITO de la Boleta" & Salto & Salto & _
                          Format(PrestamoPASO, "$###,###,##0.00")
             Campo(0).Text = "$0.00"
             Campo(0).Enabled = False
             Refresca
             DataGrid1.SetFocus
             Exit Sub
          End If
       End If
       '----- Aplico ABONITOS
       If Siono("Desea Aplicar los Abonitos Seleccionados ?") = True Then
          '----- Paso Abonito a Pagos Tradicional
          AbonitoPASO = Val(Format(Aplicado.Caption, "00000000000000.00"))
          '----- Actualizo Abonitos
          Set D1 = New ADODB.Recordset
          Sql = "SELECT * FROM AbonitosBUFFER ORDER BY Folio"
          D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          If Datavacio(D1, "") = False Then
             While Not D1.EOF
                   '----- Actualizo Abonito
                   If D1!Aplicado = "SI" Then
                      Sql = "UPDATE SICAEAbonitos SET FechaPendiente = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                           "Folio = " & D1!Folio
                      SCONEXION.Execute (Sql)
                   Else
                      Sql = "UPDATE SICAEAbonitos SET FechaPendiente = ' ' " & _
                                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                           "Folio = " & D1!Folio
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Siguiente Registro
                   D1.MoveNext
             Wend
          End If
       Else
          AbonitoPASO = 0
       End If
    End If
    '----- Salir
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Captura
                Mnu_Opciones_Captura_Click
           Case Is = 2  '----- Aplicar
                Mnu_Opciones_Aplicar_Click
           Case Is = 3 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
Private Sub Refresca()
    '----- Refresca el Data Recordset
    Set D1 = New ADODB.Recordset
    SqlNUM = "SELECT * FROM AbonitosBUFFER ORDER BY Folio"
    D1.Open SqlNUM, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    CalculaTotales
End Sub
Private Sub CalculaTotales()
    '----- Obtengo Total APLICADO
    Dim D3 As ADODB.Recordset
    Sql = "SELECT Sum(Importe) AS Suma FROM AbonitosBUFFER WHERE Aplicado = 'SI'"
    Set D3 = New ADODB.Recordset
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Aplicado.Caption = Format(IIf(IsNull(D3!Suma), 0, D3!Suma), "$###,###,##0.00")
    Aplicado.Refresh
    '----- Obtengo Total NO APLICADO
    Sql = "SELECT Sum(Importe) AS Suma FROM AbonitosBUFFER WHERE Aplicado = 'NO'"
    Set D3 = New ADODB.Recordset
    D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    NoAplicado.Caption = Format(IIf(IsNull(D3!Suma), 0, D3!Suma), "$###,###,##0.00")
    NoAplicado.Refresh
End Sub
Private Sub CargaBuffer()
    '----- Elimino Buffer
    SBUFFER.Execute ("DELETE FROM AbonitosBUFFER")
    '----- Cargo Abonitos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEAbonitos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                            "FolioBoleta = " & FolioPASO & " AND " & _
                                            "Aplicado = 'NO' " & _
                                            "ORDER BY Folio"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       While Not D1.EOF
             '----- Convierto Fecha
             VFecha = Format(Mid(D1!Fecha, 7, 2) + "/" + Mid(D1!Fecha, 5, 2) + "/" + Mid(D1!Fecha, 1, 4), "dd-mmm-yyyy")
             '----- Agrego Abonito
             Sql = "INSERT INTO AbonitosBUFFER(Folio, DFecha, FolioBoleta, Importe, Aplicado) " & _
                   "VALUES(" & D1!Folio & ", '" & VFecha & "', " & D1!FolioBoleta & ", " & D1!Importe & ", '" & D1!Aplicado & "')"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
End Sub
Private Sub ImprimeTicketAbonito(F As Long, VImp As Double, FB As Long)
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
    Printer.Print " " + AjustaCentro("FOLIO " & FB & "-" & F, 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro("A B O N I T O", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: "
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Importe Abonito: " & Format(VImp, "$###,###,##0.00")
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro(DameUsuario(NoUsuarioGLOBAL), 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioGLOBAL), 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

