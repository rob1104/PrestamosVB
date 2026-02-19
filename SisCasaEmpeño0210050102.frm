VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MEUtileriasInventarioRestauracion 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - ELECTRONICOS - Opciones: Utilerías: Inventario: Restauración de Inventario"
   ClientHeight    =   1905
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8070
   Icon            =   "SisCasaEmpeño0210050102.frx":0000
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1905
   ScaleWidth      =   8070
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
      Height          =   315
      Left            =   120
      ScaleHeight     =   255
      ScaleWidth      =   7755
      TabIndex        =   1
      Top             =   1500
      Width           =   7815
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8070
      _ExtentX        =   14235
      _ExtentY        =   1588
      ButtonWidth     =   3757
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   2
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "           F6 Confirmar           "
            Object.ToolTipText     =   "Confirmar"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "      F9 Salir      "
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   13
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   2640
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   13
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":24B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":27CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":2AE8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0210050102.frx":2F3A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Estatus 
      Alignment       =   2  'Center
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
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1020
      Width           =   7815
   End
   Begin VB.Menu Mnu_Opciones 
      Caption         =   "&Opciones"
      Begin VB.Menu Mnu_Opciones_Confirmar 
         Caption         =   "Confirmar"
         Shortcut        =   {F6}
      End
      Begin VB.Menu Mnu_Opciones_Salir 
         Caption         =   "Salir"
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MEUtileriasInventarioRestauracion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MEUtileriasInventarioRestauracion
'   ARCHIVO     : SisCasaEmpeño0210050102.frm
'   FUNCION     : OPCIONES: ELECTRONICOS: UTILERIAS: INVENTARIO: RESTAURACION DE INVENTARIO
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 24-JUN-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Private Sub Mnu_Opciones_Confirmar_Click()
    '----- Conversión de Archivos
    If Siono("Desea Continuar con este Proceso ?") = True Then
       Screen.MousePointer = 11
       '----- Eliminando Inventario Actual
       SCONEXION.Execute ("DELETE FROM SICAEInventario")
       '****************************************
       '*                                      *
       '*     Restauración de las ENTRADAS     *
       '*                                      *
       '****************************************
       Estatus.Caption = "RESTAURANDO ENTRADAS"
       Estatus.Refresh
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEMovimientosInventarioDetalle WHERE TipoMovimiento = 'E' " & _
                                                           "ORDER BY NoClasificacion, " & _
                                                                    "NoSubClasificacion, " & _
                                                                    "NoCodigo"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          D1.MoveLast
          Registros = D1.RecordCount
          D1.MoveFirst
          Avance.Visible = True
          Avance.Cls
          Contador = 0
          For I = 1 To Registros
              '----- Despliego Línea de Avance
              Contador = Contador + 1
              UpdateStatus NARANJA, "PROCESANDO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
              '----- Afecto Inventario
              AfectaInventarioProducto D1!NoClasificacion, D1!NoSubClasificacion, D1!NoCodigo, "+", D1!Cantidad
              '----- Siguiente Registro
              D1.MoveNext
          Next I
          Avance.Cls
          Avance.Visible = False
       End If
       '***************************************
       '*                                     *
       '*     Restauración de las SALIDAS     *
       '*                                     *
       '***************************************
       Estatus.Caption = "RESTAURANDO SALIDAS"
       Estatus.Refresh
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEMovimientosInventarioDetalle WHERE TipoMovimiento = 'S' " & _
                                                             "ORDER BY NoClasificacion, " & _
                                                                      "NoSubClasificacion, " & _
                                                                      "NoCodigo"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          D1.MoveLast
          Registros = D1.RecordCount
          D1.MoveFirst
          Avance.Visible = True
          Avance.Cls
          Contador = 0
          For I = 1 To Registros
              '----- Despliego Línea de Avance
              Contador = Contador + 1
              UpdateStatus NARANJA, "PROCESANDO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
              '----- Afecto Inventario
              AfectaInventarioProducto D1!NoClasificacion, D1!NoSubClasificacion, D1!NoCodigo, "-", D1!Cantidad
              '----- Siguiente Registro
              D1.MoveNext
          Next I
          Avance.Cls
          Avance.Visible = False
       End If
       '********************************************
       '*                                          *
       '*     Restauración de las DEVOLUCIONES     *
       '*                                          *
       '********************************************
       Estatus.Caption = "RESTAURANDO DEVOLUCIONES"
       Estatus.Refresh
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEMovimientosInventarioDetalle WHERE TipoMovimiento = 'D' " & _
                                                             "ORDER BY NoClasificacion, " & _
                                                                      "NoSubClasificacion, " & _
                                                                      "NoCodigo"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          D1.MoveLast
          Registros = D1.RecordCount
          D1.MoveFirst
          Avance.Visible = True
          Avance.Cls
          Contador = 0
          For I = 1 To Registros
              '----- Despliego Línea de Avance
              Contador = Contador + 1
              UpdateStatus NARANJA, "PROCESANDO   " & Format(Contador, "###,##0") & " / " & Format(Registros, "###,##0") & "     ", Avance, Contador / Registros, True
              '----- Afecto Inventario
              AfectaInventarioProducto D1!NoClasificacion, D1!NoSubClasificacion, D1!NoCodigo, "+", D1!Cantidad
              '----- Siguiente Registro
              D1.MoveNext
          Next I
          Avance.Cls
          Avance.Visible = False
       End If
       '----- Eliminando Inventario en CERO
       Sql = "DELETE FROM SICAEInventario WHERE Cantidad = 0"
       SCONEXION.Execute (Sql)
       Mensaje "Proceso de Restauración de Inventario realizado Exitosamente"
    End If
    Unload Me
End Sub
Private Sub Mnu_Opciones_Salir_Click()
    Unload Me
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1 '----- Confirmar
                Mnu_Opciones_Confirmar_Click
           Case Is = 2 '----- Salir
                Mnu_Opciones_Salir_Click
    End Select
End Sub
