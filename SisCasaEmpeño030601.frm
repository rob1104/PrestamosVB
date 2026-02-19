VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBSoporteAdministrativoRegresoCierreDiario 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - BOLETAS - Configuración: Soporte Administrativo: Regreso de Cierre Diario"
   ClientHeight    =   2205
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   9105
   Icon            =   "SisCasaEmpeño030601.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2205
   ScaleWidth      =   9105
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FFolio 
      Height          =   1275
      Left            =   60
      TabIndex        =   0
      Top             =   900
      Width           =   9015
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
         Left            =   180
         ScaleHeight     =   315
         ScaleWidth      =   8595
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   720
         Width           =   8655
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
         Left            =   1920
         TabIndex        =   3
         Top             =   300
         Width           =   6915
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Último Cierre:"
         Height          =   195
         Left            =   180
         TabIndex        =   1
         Top             =   360
         Width           =   2055
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9105
      _ExtentX        =   16060
      _ExtentY        =   1588
      ButtonWidth     =   3360
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar         "
            Object.ToolTipText     =   "Regresar Cierre Diario"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   20
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   60
      Top             =   2760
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
            Picture         =   "SisCasaEmpeño030601.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":3FB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":42D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":45EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":4904
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":51DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030601.frx":5630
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
         Caption         =   "Salir"
         Index           =   2
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBSoporteAdministrativoRegresoCierreDiario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBSoporteAdministrativoRegresoCierreDiario
'   ARCHIVO     : SisCasaEmpeño030601.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION: SOPORTE ADMINISTRATIVO: REGRESAR EL CIERRE DIARIO
'   FECHA INICIO: 05-MAR-2011
'   FECHA U.MOD.: 21-FEB-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VFechaULTIMOCierre As String
Private Sub Form_Load()
    '----- Determino Fecha de Último CIERRE
    VFechaULTIMOCierre = DameFechaUltimoCierre(NoSucursalGLOBAL)
    LFecha.Caption = Format(VFechaULTIMOCierre, "dddd, mmmm dd yyyy")
End Sub
Private Sub Opciones_Click(Index As Integer)
    If VFechaULTIMOCierre = "NO HAY CIERRE" Then
       Mensaje "NO hay ningún cierre realizado, opción NO Procede"
       Unload Me
       Exit Sub
    End If
    Select Case Index
           Case Is = 1
                '----- REGRESO DE CIERRE DIARIO
                If Siono("Desea Continuar con el Proceso de REGRESO de Cierre Diario ?") = True Then
                   Screen.MousePointer = 11
                   '*****************************************
                   '*                                       *
                   '*     CAMBIO FECHA DE ULTIMO CIERRE     *
                   '*                                       *
                   '*****************************************
                   Sql = "UPDATE SICAESaldosControl SET FechaCorteCartera = '" & Format(CDate(VFechaULTIMOCierre) - 1, "yyyymmdd") & "', " & _
                                                       "FechaCorteDolares = '" & Format(CDate(VFechaULTIMOCierre) - 1, "yyyymmdd") & "', " & _
                                                       "FechaCorteMonedaNacional = '" & Format(CDate(VFechaULTIMOCierre) - 1, "yyyymmdd") & "', " & _
                                                       "FechaInicioMonedaNacional = '" & Format(CDate(VFechaULTIMOCierre) - 1, "yyyymmdd") & "' " & _
                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL
                   SCONEXION.Execute (Sql)
                   '*************************************
                   '*                                   *
                   '*     ELIMINO SALDOS DE CARTERA     *
                   '*                                   *
                   '*************************************
                   Sql = "DELETE FROM SICAESaldosCartera WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "Fecha = '" & Format(VFechaULTIMOCierre, "yyyymmdd") & "'"
                   SCONEXION.Execute (Sql)
                   '*************************************
                   '*                                   *
                   '*     ELIMINO SALDOS DE DOLARES     *
                   '*                                   *
                   '*************************************
                   Sql = "DELETE FROM SICAESaldosDolares WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "Fecha = '" & Format(VFechaULTIMOCierre, "yyyymmdd") & "'"
                   SCONEXION.Execute (Sql)
                   '*********************************************
                   '*                                           *
                   '*     ELIMINO SALDOS DE MONEDA NACIONAL     *
                   '*                                           *
                   '*********************************************
                   Sql = "DELETE FROM SICAESaldosMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                     "Fecha = '" & Format(VFechaULTIMOCierre, "yyyymmdd") & "'"
                   SCONEXION.Execute (Sql)
                   '***************************************************
                   '*                                                 *
                   '*     ELIMINO SALDOS DE INVENTARIO DE BOLETAS     *
                   '*                                                 *
                   '***************************************************
                   Sql = "DELETE FROM SICAESaldosInventarioBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                        "Fecha = '" & Format(VFechaULTIMOCierre, "yyyymmdd") & "'"
                   SCONEXION.Execute (Sql)
                   '*************************************************
                   '*                                               *
                   '*     ELIMINO CIERRE DE MOVIMIENTOS DIARIOS     *
                   '*                                               *
                   '*************************************************
                   Sql = "DELETE FROM SICAEMovimientosDiarios WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Fecha = '" & Format(VFechaULTIMOCierre, "yyyymmdd") & "'"
                   SCONEXION.Execute (Sql)
                   '*******************************
                   '*                             *
                   '*     ELIMINO DIA CERRADO     *
                   '*                             *
                   '*******************************
                   Sql = "DELETE FROM SICAECierreDiario WHERE Fecha = '" & Format(VFechaULTIMOCierre, "yyyymmdd") & "'"
                   SCONEXION.Execute (Sql)
                   Avance.Cls
                   Screen.MousePointer = 0
                   '----- Despliego Proceso Terminado
                   Mensaje "El Proceso de REGRESO DE CIERRE DIARIO terminó Exitosamente"
                   '----- Despliego Sucursal
                   MBMenuPrincipal.Caption = "    SICAE - Sistema de Casas de Empeño  - 4.02.21 -   Sucursal   " & NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL + " [" + Format(NoSucursalGLOBAL, "00") + "]   Fecha de Cierre: " & Format(DameFechaUltimoCierre(NoSucursalGLOBAL), "dd-mmm-yyyy")
                   Unload Me
                   Exit Sub
                   Screen.MousePointer = 0
                End If
           
           Case Is = 2
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Regreso de Cierre Diario
                Opciones_Click 1
           Case Is = 2  '----- Salir
                Opciones_Click 2
    End Select
End Sub
