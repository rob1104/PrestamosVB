VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBReportesOperativosCotizacionPlata 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Reportes: Operativos: Cotización de Plata"
   ClientHeight    =   1365
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9990
   Icon            =   "SisCasaEmpeño0208020408.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1365
   ScaleWidth      =   9990
   StartUpPosition =   1  'CenterOwner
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
      ScaleWidth      =   9795
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   960
      Width           =   9855
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9990
      _ExtentX        =   17621
      _ExtentY        =   1588
      ButtonWidth     =   3440
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "         F6 Confirmar         "
            Object.ToolTipText     =   "Imprimir Reporte"
            ImageIndex      =   10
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
      Top             =   2400
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   11
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208020408.frx":2EC6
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
Attribute VB_Name = "MBReportesOperativosCotizacionPlata"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBReportesOperativosCotizacionPlata
'   ARCHIVO     : SisCasaEmpeño0208020408.frm
'   FUNCION     : OPCIONES: BOLETAS: REPORTES: OPERATIVOS: COTIZACION DE PLATA
'   FECHA INICIO: 07-MAY-2011
'   FECHA U.MOD.: 08-AGO-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Form_Unload(Cancel As Integer)
    If SwSALIR <> 0 Then
       Cancel = True
    End If
End Sub
Private Sub Mnu_Opciones_Imprimir_Click()
    '----- Establezco Controles
    Mnu_Opciones.Enabled = False
    Toolbar1.Buttons(1).Enabled = False
    Toolbar1.Buttons(2).Enabled = False
    Screen.MousePointer = 11
    SwSALIR = 1
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM CatalogoCotizacionOroBUFFER")
    '----- Selecciono Datos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECotizacionPlata WHERE SysKey = 1"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Obtengo Cantidad de Registros a Recorrer
       D1.MoveLast
       Registros = D1.RecordCount
       D1.MoveFirst
       Contador = 0
       '----- Recorro todos los registros seleccionados
       While Not D1.EOF
             '----- Barra de Avance
             Contador = Contador + 1
             UpdateStatus NARANJA, "COTIZACION PLATA  ", Avance, Contador / Registros, True
             '----- Inserto Datos en Buffer de Impresión
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01) " & _
                   "VALUES(1, 'LEY 500', " & D1!Ley500 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01) " & _
                   "VALUES(2, 'LEY 720', " & D1!Ley720 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01) " & _
                   "VALUES(3, 'LEY 900', " & D1!Ley900 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01) " & _
                   "VALUES(4, 'LEY 925', " & D1!Ley925 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01) " & _
                   "VALUES(5, 'LEY 999', " & D1!Ley999 & ")"
             SBUFFER.Execute (Sql)
             Sql = "INSERT INTO CatalogoCotizacionOroBUFFER(NoCotizacion, Nombre, Valor01) " & _
                   "VALUES(6, 'JOYERIA 925', " & D1!Joyeria925 & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    '----- Verifico si hay datos que Imprimir
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM CatalogoCotizacionOroBUFFER"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = True Then
       Mnu_Opciones.Enabled = True
       Toolbar1.Buttons(1).Enabled = True
       Toolbar1.Buttons(2).Enabled = True
       SwSALIR = 0
       MensajeError "NO hay Datos que Imprimir"
       D2.Close
       Exit Sub
    End If
    D2.Close
    '----- Cotización de la Plata
    Screen.MousePointer = 0
    SCRParametro = "": SCROrden = 0
    VCRParametros = 7
    VCRReporte = "Sicae0208020408.RPT"
    TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
    TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
    TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
    TCRParametros(4) = "Nombre": CRParametros(4) = "COTIZACION DE PLATA"
    TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
    TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
    TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
    '----- Ejecuto Reporte
    MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: COTIZACION DE PLATA"
    MBReporteGeneral.Show 1
    '----- Restablezco Controles
    Avance.Cls
    Mnu_Opciones.Enabled = True
    Toolbar1.Buttons(1).Enabled = True
    Toolbar1.Buttons(2).Enabled = True
    SwSALIR = 0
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

