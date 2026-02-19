VERSION 5.00
Begin VB.Form MBCapturaPagosMultiples 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura"
   ClientHeight    =   4695
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9900
   Icon            =   "SisCasaEmpeño9963.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4695
   ScaleWidth      =   9900
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Folios 
      Height          =   315
      Left            =   3240
      Picture         =   "SisCasaEmpeño9963.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Despliega Folios"
      Top             =   540
      Width           =   315
   End
   Begin VB.ComboBox Caja 
      Height          =   315
      Left            =   5040
      TabIndex        =   2
      Top             =   540
      Width           =   3855
   End
   Begin VB.CommandButton Cancelar 
      Caption         =   "&Cancelar"
      Height          =   435
      Left            =   1440
      TabIndex        =   5
      Top             =   4200
      Width           =   1275
   End
   Begin VB.CommandButton Aceptar 
      Caption         =   "&Aceptar"
      Height          =   435
      Left            =   120
      TabIndex        =   4
      Top             =   4200
      Width           =   1275
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   1
      Left            =   5040
      TabIndex        =   3
      Top             =   900
      Width           =   1995
   End
   Begin VB.TextBox Campo 
      Alignment       =   1  'Right Justify
      Height          =   315
      Index           =   0
      Left            =   1440
      TabIndex        =   0
      Top             =   540
      Width           =   1695
   End
   Begin VB.Label LObservacion 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   2775
      Left            =   1440
      TabIndex        =   12
      Top             =   1260
      Width           =   8355
   End
   Begin VB.Label LPago 
      Caption         =   "Importe a Pagar:"
      Height          =   255
      Left            =   3720
      TabIndex        =   11
      Top             =   960
      Width           =   1755
   End
   Begin VB.Label LImporte 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   9.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   315
      Left            =   1440
      TabIndex        =   10
      Top             =   900
      Width           =   2115
   End
   Begin VB.Label Label1 
      Caption         =   "Importe Gasto:"
      Height          =   195
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   1755
   End
   Begin VB.Label LFolio 
      Caption         =   "Folio Entrada:"
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   600
      Width           =   2415
   End
   Begin VB.Label LManual 
      Caption         =   "Número de Caja:"
      Height          =   195
      Index           =   0
      Left            =   3720
      TabIndex        =   7
      Top             =   600
      Width           =   2415
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CAPTURA DE PAGOS MULTIPLES"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   315
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   9675
   End
   Begin VB.Label Label3 
      Caption         =   "Observación:"
      Height          =   195
      Left            =   120
      TabIndex        =   13
      Top             =   1320
      Width           =   1755
   End
End
Attribute VB_Name = "MBCapturaPagosMultiples"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaPagosMultiples
'   ARCHIVO     : SisCasaEmpeño9963.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE PAGOS MULTIPLES
'   FECHA INICIO: 15-JUN-2011
'   FECHA U.MOD.: 25-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Aceptar_Click()
    '----- Valido Importe con más de 1 Punto DECIMAL
    If ValidaPuntos(Campo(1).Text) = "SI" Then
       MensajeError "El Importe a Pagar es Inválido porque tiene más de 1 Punto Decimal"
       Campo(1).BackColor = YELLOW
       Campo(1).SelStart = 0
       Campo(1).SelLength = Len(Campo(1).Text)
       Campo(1).SetFocus
       Exit Sub
    End If
    '----- Valido que no este Repetido el Folio
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosMultiplesBUFFER WHERE Folio = " & Val(Campo(0).Text)
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       MensajeError "Número de Folio YA Existente en Pantalla de Captura"
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Guardo Valores Temporales
    FolioPASO = Val(Campo(0).Text)
    CajaPASO = DameNumeroCaja(Caja.Text)
    ImporteGastoPASO = Val(Format(LImporte.Caption, "000000000000000.00"))
    ImportePagoPASO = Val(Format(Campo(1).Text, "000000000000000.00"))
    If MovimientoPASO = "ENTRADA" Then
       '----- Obtengo DATOS de GASTO
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                      "FolioGasto = " & Val(Campo(0).Text) & " AND " & _
                                                      "Estatus = 'A'"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          '----- Obtengo Observación
          ObservacionPASO = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
          '----- Obtengo Concepto
          NoConceptoPASO = IIf(IsNull(D1!NoConcepto), 0, D1!NoConcepto)
       End If
    Else
       '----- Obtengo DATOS de ENTRADA
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "FolioEntrada = " & Val(Campo(0).Text) & " AND " & _
                                                         "Estatus = 'A'"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          '----- Obtengo Observación
          ObservacionPASO = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
          '----- Obtengo Concepto
          NoConceptoPASO = IIf(IsNull(D1!NoConcepto), 0, D1!NoConcepto)
       End If
    End If
    Unload Me
    Exit Sub
End Sub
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
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "###########0.00")
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       FolioPASO = 0
       CajaPASO = 0
       ImporteGastoPASO = 0
       ImportePagoPASO = 0
       ObservacionPASO = ""
       Unload Me
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          If MovimientoPASO = "ENTRADA" Then
             '**********************************
             '*                                *
             '*      Valido Folio de GASTO     *
             '*                                *
             '**********************************
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "FolioGasto = " & Val(Campo(0).Text) & " AND " & _
                                                            "Estatus = 'A'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = True Then
                MensajeError "El Folio del Gasto General NO Existe"
                Campo(0).SetFocus
                Exit Sub
             Else
                '----- Valido si está PAGADO el GASTO
                If D1!Pagado = "SI" Then
                   MensajeError "El Folio de Gasto Capturado YA está PAGADO"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Obtengo Observación
                ObservacionPASO = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
                LObservacion.Caption = DameConceptoFlujoCaja(D1!NoConcepto) + Salto + Salto + ObservacionPASO
                '----- Obtengo Concepto
                NoConceptoPASO = IIf(IsNull(D1!NoConcepto), 0, D1!NoConcepto)
                '----- Obtengo Importe
                ImportePASO = IIf(IsNull(D1!Importe), 0, D1!Importe)
                LImporte.Caption = Format(ImportePASO, "$###,###,##0.00")
                Campo(1).Text = Format(ImportePASO, "$###,###,##0.00")
             End If
          Else
             '************************************
             '*                                  *
             '*      Valido Folio de ENTRADA     *
             '*                                  *
             '************************************
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "FolioEntrada = " & Val(Campo(0).Text) & " AND " & _
                                                               "Estatus = 'A'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             If Datavacio(D1, "") = True Then
                MensajeError "El Folio de la Entrada a Caja NO Existe"
                Campo(0).SetFocus
                Exit Sub
             Else
                '----- Valido si está PAGADA la ENTRADA
                If D1!Pagado = "SI" Then
                   MensajeError "El Folio de Entrada Capturado YA está PAGADO"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Obtengo Observación
                ObservacionPASO = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
                LObservacion.Caption = DameConceptoFlujoCaja(D1!NoConcepto) + Salto + Salto + ObservacionPASO
                '----- Obtengo Concepto
                NoConceptoPASO = IIf(IsNull(D1!NoConcepto), 0, D1!NoConcepto)
                '----- Obtengo Importe
                ImportePASO = IIf(IsNull(D1!Importe), 0, D1!Importe)
                LImporte.Caption = Format(ImportePASO, "$###,###,##0.00")
                Campo(1).Text = Format(ImportePASO, "$###,###,##0.00")
             End If
          End If
       End If
       If Index = 1 Then
          '----- Valido Importe
          If Val(Format(Campo(1).Text, "000000000000.00")) > Val(Format(LImporte, "000000000000.00")) Then
             If MovimientoPASO = "ENTRADA" Then
                MensajeError "El Importe a Pagar es MAYOR que el Importe del Gasto"
             Else
                MensajeError "El Importe a Pagar es MAYOR que el Importe de la Entrada"
             End If
             Campo(1).SetFocus
             Exit Sub
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "3")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
    If Index = 1 Then Campo(1).Text = Format(Campo(1).Text, "$###,###,##0.00")
End Sub
Private Sub Cancelar_Click()
    '----- Cancelar Cambio de Comisiones
    FolioPASO = 0
    CajaPASO = 0
    ImporteGastoPASO = 0
    ImportePagoPASO = 0
    ObservacionPASO = ""
    Unload Me
End Sub
Private Sub Folios_Click()
    '------ Despliega Posibles Folios sin PAGAR
    VarPaso13 = 0
    If MovimientoPASO = "ENTRADA" Then
       '----- Cargo Gastos
       SqlCargaNUME = "SELECT FolioGasto AS Folio, * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                    "Pagado = 'NO' AND " & _
                                                                                    "Importe <> 0 AND " & _
                                                                                    "Estatus = 'A' " & _
                                                                                    "ORDER BY FolioGasto"
    Else
       '----- Cargo Entradas
       SqlCargaNUME = "SELECT FolioEntrada AS Folio, * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                         "Pagado = 'NO' AND " & _
                                                                                         "Importe <> 0 AND " & _
                                                                                         "Estatus = 'A' " & _
                                                                                         "ORDER BY FolioEntrada"
    End If
    MBMuestraFoliosAPagar.Show 1
    DoEvents
    '----- Valido Folio
    If VarPaso13 = 0 Then
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Obtengo Datos del Folio
    Campo(0).Text = VarPaso13
    If MovimientoPASO = "ENTRADA" Then
       '**********************************
       '*                                *
       '*      Valido Folio de GASTO     *
       '*                                *
       '**********************************
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEGastosGenerales WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                      "FolioGasto = " & Val(Campo(0).Text) & " AND " & _
                                                      "Estatus = 'A'"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Folio del Gasto General NO Existe"
          Campo(0).SetFocus
          Exit Sub
       Else
          '----- Valido si está PAGADO el GASTO
          If D1!Pagado = "SI" Then
             MensajeError "El Folio de Gasto Capturado YA está PAGADO"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Obtengo Observación
          ObservacionPASO = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
          LObservacion.Caption = DameConceptoFlujoCaja(D1!NoConcepto) + Salto + Salto + ObservacionPASO
          '----- Obtengo Concepto
          NoConceptoPASO = IIf(IsNull(D1!NoConcepto), 0, D1!NoConcepto)
          '----- Obtengo Importe
          ImportePASO = IIf(IsNull(D1!Importe), 0, D1!Importe)
          LImporte.Caption = Format(ImportePASO, "$###,###,##0.00")
          Campo(1).Text = Format(ImportePASO, "$###,###,##0.00")
       End If
    Else
       '************************************
       '*                                  *
       '*      Valido Folio de ENTRADA     *
       '*                                  *
       '************************************
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEGastosEntradasCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "FolioEntrada = " & Val(Campo(0).Text) & " AND " & _
                                                         "Estatus = 'A'"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = True Then
          MensajeError "El Folio de la Entrada a Caja NO Existe"
          Campo(0).SetFocus
          Exit Sub
       Else
          '----- Valido si está PAGADA la ENTRADA
          If D1!Pagado = "SI" Then
             MensajeError "El Folio de Entrada Capturado YA está PAGADO"
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Obtengo Observación
          ObservacionPASO = IIf(IsNull(D1!Observacion), "", Trim(D1!Observacion))
          LObservacion.Caption = DameConceptoFlujoCaja(D1!NoConcepto) + Salto + Salto + ObservacionPASO
          '----- Obtengo Concepto
          NoConceptoPASO = IIf(IsNull(D1!NoConcepto), 0, D1!NoConcepto)
          '----- Obtengo Importe
          ImportePASO = IIf(IsNull(D1!Importe), 0, D1!Importe)
          LImporte.Caption = Format(ImportePASO, "$###,###,##0.00")
          Campo(1).Text = Format(ImportePASO, "$###,###,##0.00")
       End If
    End If
    Campo(1).SetFocus
End Sub
Private Sub Form_Load()
    '----- Proceso inicial al cargar la forma
    Screen.MousePointer = 11
    '----- Se definen longitudes máximas de campos a capturar
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 15
    '----- Cargo Cajas
    CargoCajas
    '----- Valido Letreros
    If MovimientoPASO = "ENTRADA" Then
       LFolio.Caption = "Folio Gasto:"
    Else
       LFolio.Caption = "Folio Entrada:"
    End If
    Caja.Text = DameNombreCaja(NumeroCAJA)
    Caja.Enabled = False
    Screen.MousePointer = 0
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

