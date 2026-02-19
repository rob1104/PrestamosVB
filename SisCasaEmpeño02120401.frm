VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MMProcesosOroPlataSalidas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ORO Y PLATA - Opciones: Procesos: Salidas de Oro y Plata"
   ClientHeight    =   8490
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10245
   Icon            =   "SisCasaEmpeño02120401.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   10245
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Proceso 
      BackColor       =   &H00FFFFFF&
      Height          =   1515
      Left            =   2880
      ScaleHeight     =   1455
      ScaleWidth      =   4335
      TabIndex        =   8
      Top             =   8820
      Visible         =   0   'False
      Width           =   4395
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
         Left            =   120
         ScaleHeight     =   315
         ScaleWidth      =   4035
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   900
         Width           =   4095
      End
      Begin VB.Label Titulo 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "Salida de Monedas, espere un Momento por favor !!!!"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   615
         Left            =   120
         TabIndex        =   9
         Top             =   120
         Width           =   4095
      End
   End
   Begin VB.Frame FFolio 
      Height          =   675
      Left            =   60
      TabIndex        =   2
      Top             =   900
      Width           =   10155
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
         Left            =   900
         TabIndex        =   5
         Top             =   240
         Width           =   9135
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Width           =   2055
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   6855
      Left            =   60
      TabIndex        =   1
      Top             =   1620
      Width           =   10155
      Begin MSDataGridLib.DataGrid DMonedas 
         Bindings        =   "SisCasaEmpeño02120401.frx":030A
         Height          =   5955
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   10504
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   2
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
         ColumnCount     =   6
         BeginProperty Column00 
            DataField       =   "NoTipo"
            Caption         =   "No."
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Descripcion"
            Caption         =   "Descripción"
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
            DataField       =   "Ley"
            Caption         =   "Ley"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "Gramos"
            Caption         =   "Gramos"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Precio"
            Caption         =   "Precio"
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
         BeginProperty Column05 
            DataField       =   "Total"
            Caption         =   "Total"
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
               ColumnWidth     =   510.236
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   4320
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   645.165
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1035.213
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1184.882
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1590.236
            EndProperty
         EndProperty
      End
      Begin VB.Label LTotalPesos 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   14.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   435
         Left            =   7320
         TabIndex        =   6
         Top             =   6300
         Width           =   2715
      End
      Begin VB.Label Label6 
         Caption         =   "Total Pesos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5820
         TabIndex        =   7
         Top             =   6420
         Width           =   1755
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   4
      Top             =   0
      Width           =   10245
      _ExtentX        =   18071
      _ExtentY        =   1588
      ButtonWidth     =   3651
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "     F5 Cargar Compras     "
            Object.ToolTipText     =   "Cargar todas las Compras de Oro y Plata Vigentes"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "  F6 Confirmar  "
            Object.ToolTipText     =   "Dar Salida a las Monedas"
            ImageIndex      =   21
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos "
            ImageIndex      =   22
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   23
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   300
      Top             =   9300
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   23
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":031E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":0BF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":0F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":122C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":1546
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":1860
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":1B7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":1E94
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":21AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":2A88
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":2DA2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":367C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":3996
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":4270
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":4B4A
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":4E64
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":517E
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":5498
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":57B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":5ACC
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":5DE6
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":6238
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño02120401.frx":6B12
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   120
      Top             =   8880
      Visible         =   0   'False
      Width           =   1995
      _ExtentX        =   3519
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
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Cargar Compras de Oro y Plata"
         Index           =   1
         Shortcut        =   {F5}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   2
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   3
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   4
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MMProcesosOroPlataSalidas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MMProcesosOroPlataSalidas
'   ARCHIVO     : SisCasaEmpeño02120401.frm
'   FUNCION     : OPCIONES: ORO Y PLATA: UTILERIAS: SALIDAS DE ORO Y PLATA
'   FECHA INICIO: 01-MAR-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VConsecutivo As Long
Private Sub Form_Load()
    '----- Determino Fecha de Adjudicación
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Inicializo Valores
    Limpiar
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Establezco Controles
                Toolbar1.Buttons(1).Enabled = False
                Toolbar1.Buttons(2).Enabled = False
                Toolbar1.Buttons(3).Enabled = False
                Toolbar1.Buttons(4).Enabled = False
                DoEvents
                '----- Despliego Mensaje
                Titulo.Caption = "Cargando Oro y Plata, espere un Momento por favor"
                Proceso.Left = (Me.width - Proceso.width) / 2
                Proceso.Top = (Me.height - Proceso.height) / 2
                Avance.Visible = False
                Avance.Cls
                Proceso.Visible = True
                '----- Elimino BUFFER
                SBUFFER.Execute ("DELETE FROM SalidasMonedasBUFFER")
                '----- Cargo Oro y Plata para dar Salida
                Screen.MousePointer = 11
                DoEvents
                Set D0 = New ADODB.Recordset
                '----- Determino la Selección de Oro y Plata
                Sql = "SELECT NoSucursal, NoTipo, Ley, Precio, SUM(CantidadMonedas) AS SCantidad, SUM(Gramos) AS SGramos, SUM(Total) AS STotal, Estatus " & _
                      "FROM SICAEOroPlataDetalle " & _
                      "GROUP BY NoSucursal, NoTipo, Ley, Estatus, Precio " & _
                      "HAVING Estatus = 'V' AND " & _
                             "NoSucursal = " & NoSucursalGLOBAL & " " & _
                             "ORDER BY NoTipo, Ley"
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   '----- Obtengo Cantidad de Registros a Recorrer
                   D0.MoveLast
                   Registros = D0.RecordCount
                   D0.MoveFirst
                   Contador = 0
                   Avance.Visible = True
                   Avance.Cls
                   While Not D0.EOF
                         '----- Barra de Avance
                         Contador = Contador + 1
                         UpdateStatus NARANJA, "CARGANDO  ", Avance, Contador / Registros, True
                         '----- Inserto Folios Posibles para Enajenar
                         Sql = "INSERT INTO SalidasMonedasBUFFER(Consecutivo, NoTipo, Descripcion, Ley, Gramos, Precio, CantidadMonedas, Total) " & _
                               "VALUES(" & Contador & ", " & D0!NoTipo & ", '" & DameNombreTipoMoneda(D0!NoTipo) & "', " & D0!Ley & ", " & D0!SGramos & ", " & D0!Precio & ", " & D0!SCantidad & ", " & D0!STotal & ")"
                         SBUFFER.Execute (Sql)
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                Screen.MousePointer = 0
                '----- Calculo Totales
                CalculaTotales
                '----- Selecciono Datos Cargados en Buffer
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SalidasMonedasBUFFER ORDER BY Descripcion"
                D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                Set Data1.Recordset = D1
                If Datavacio(D1, "") = True Then
                   Mensaje "NO hay Oro y Plata Vigentes"
                   Limpiar
                   Toolbar1.Buttons(1).Enabled = True
                   Toolbar1.Buttons(2).Enabled = True
                   Toolbar1.Buttons(3).Enabled = True
                   Toolbar1.Buttons(4).Enabled = True
                   Exit Sub
                End If
                '----- Establezco Controles
                Toolbar1.Buttons(2).Enabled = True
                Toolbar1.Buttons(3).Enabled = True
                Toolbar1.Buttons(4).Enabled = True
                Opciones(1).Enabled = False
                Proceso.Visible = False
                DMonedas.Enabled = True
                DMonedas.SetFocus
           
           Case Is = 2
                '----- Valido que haya Oro y Plata Cargadas
                If Datavacio(Data1.Recordset, "") = True Then
                   MensajeError "NO Existen Oro y Plata Cargadas para dar Salida"
                   Limpiar
                   Exit Sub
                End If
                '----- Confirmar Salida de Oro y Plata
                If Siono("Desea Confirmar la Salida de Oro y Plata MARCADOS ?") = True Then
                   '----- Despliego Mensaje
                   Titulo.Caption = "Salida de Oro y Plata, espere un Momento por favor"
                   Proceso.Left = (Me.width - Proceso.width) / 2
                   Proceso.Top = (Me.height - Proceso.height) / 2
                   Proceso.Visible = True
                   Avance.Visible = False
                   DoEvents
                   Screen.MousePointer = 11
                   '----- Cambio Estatus a Datos General
                   Sql = "UPDATE SICAEOroPlataGeneral SET Estatus = 'S', " & _
                                                         "FechaSalida = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                         "HoraSalida = '" & DeterminaHoraServidor() & "', " & _
                                                         "NoUsuarioSalida = " & NoUsuarioGLOBAL & " " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Estatus = 'V'"
                   SCONEXION.Execute (Sql)
                   '----- Cambio Estatus a Datos Detalle
                   Sql = "UPDATE SICAEOroPlataDetalle SET Estatus = 'S' " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Estatus = 'V'"
                   SCONEXION.Execute (Sql)
                   Proceso.Visible = False
                   '----- Mando Reporte de Salidas de Oro y Plata
                   ImprimeReporteSalidasOroPlata
                   '----- Mensaje Final
                   Mensaje "Proceso de Salida de Oro y Plata con Exito"
                End If
                '----- Limpio Campos
                Toolbar1.Buttons(1).Enabled = True
                Toolbar1.Buttons(2).Enabled = True
                Toolbar1.Buttons(3).Enabled = True
                Toolbar1.Buttons(4).Enabled = True
                Opciones(1).Enabled = True
                Limpiar
                
           Case Is = 3
                '----- Limpiar Datos
                Toolbar1.Buttons(1).Enabled = True
                Toolbar1.Buttons(2).Enabled = True
                Toolbar1.Buttons(3).Enabled = True
                Toolbar1.Buttons(4).Enabled = True
                Opciones(1).Enabled = True
                Limpiar
                Exit Sub
                
           Case Is = 4
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Cargar Oro y Plata
                Opciones_Click 1
           Case Is = 2  '----- Salida de Oro y Plata Marcados
                Opciones_Click 2
           Case Is = 3  '----- Limpiar Datos
                Opciones_Click 3
           Case Is = 4 '----- Salir
                Opciones_Click 4
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    DMonedas.Enabled = False
    LTotalPesos.Caption = ""
    Proceso.Visible = False
    '----- Inicializo Oro y Plata para Darles Salida
    SBUFFER.Execute ("DELETE FROM SalidasMonedasBUFFER")
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SalidasMonedasBUFFER ORDER BY Descripcion"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub ImprimeReporteSalidasOroPlata()
    Set D1 = New ADODB.Recordset
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM SalidasMonedasBUFFER")
    '----- Selecciono Oro y Plata
    Sql = "SELECT * FROM SICAEOroPlataGeneral WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Estatus = 'S' AND " & _
                                                   "FechaSalida = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                   "ORDER BY Folio"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       D1.MoveFirst
       While Not D1.EOF
             '----- Recorro Detalle
             Set D2 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEOroPlataDetalle WHERE NoSucursal = " & D1!NoSucursal & " AND " & _
                                                            "Folio = " & D1!Folio & " " & _
                                                            "ORDER BY Consecutivo"
             D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D2, "") = False Then
                While Not D2.EOF
                      '----- Inserto Folios
                      Sql = "INSERT INTO SalidasMonedasBUFFER(Folio, NoMoneda, NoTipo, Descripcion, Ley, Gramos, Precio, CantidadMonedas, Total) " & _
                            "VALUES(" & D2!Folio & ", " & D2!Consecutivo & ", " & D2!NoTipo & ", '" & DameNombreTipoMoneda(D2!NoTipo) & "', " & D2!Ley & ", " & D2!Gramos & ", " & D2!Precio & ", " & D2!CantidadMonedas & ", " & D2!Total & ")"
                      SBUFFER.Execute (Sql)
                      '----- Siguiente Registro
                      D2.MoveNext
                Wend
             End If
             '----- Siguiente Registro
             D1.MoveNext
       Wend
    End If
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SalidasMonedasBUFFER"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    If Datavacio(D1, "") = False Then
       '----- Reporte de Salidas de Oro y Plata
       SCRParametro = "": SCROrden = 0
       VCRParametros = 8
       VCRReporte = "Sicae02120401.RPT"
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "REPORTE DE SALIDAS DE ORO Y PLATA"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "FechaSalida": CRParametros(8) = Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - ORO Y PLATA - REPORTE DE SALIDAS DE ORO Y PLATA"
       MBReporteGeneral.Show 1
    End If
End Sub
Private Sub CalculaTotales()
    '----- Obtengo Total en Pesos y en Oro y Plata
    Sql = "SELECT Sum(Total) AS STotal FROM SalidasMonedasBUFFER"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    '----- Despliego Totales
    LTotalPesos.Caption = Format(IIf(IsNull(D0!STotal), 0, D0!STotal), "$###,###,##0.00")
    DoEvents
End Sub
