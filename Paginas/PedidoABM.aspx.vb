Imports BSC.Data

Public Class PedidoABM
    Inherits System.Web.UI.Page

#Region "Constantes"
    Private Const NO_ACTION As String = "0"
    Private Const TO_PRINT As String = "1"
    Private Const PRINTED As String = "2"
    Protected WithEvents txtLotExt As System.Web.UI.WebControls.TextBox
    Protected WithEvents lblErrLotExt As System.Web.UI.WebControls.Label
    Protected WithEvents txtAnoExt As System.Web.UI.WebControls.TextBox
    Protected WithEvents rfv_txtAnoExt As System.Web.UI.WebControls.RequiredFieldValidator
    Protected WithEvents cv_txtAnoExt As System.Web.UI.WebControls.CompareValidator
    Protected WithEvents rv_txtCantid As System.Web.UI.WebControls.RangeValidator
    Protected WithEvents rfv_txtCantid As System.Web.UI.WebControls.RequiredFieldValidator
    Protected WithEvents rfv_txtSalExt As System.Web.UI.WebControls.RequiredFieldValidator
    Private Const TO_VALID As String = "3"
#End Region

#Region "Propiedades"
    Private Enum EstadoEnum
        Cabecera = 0
        Tambores = 1
    End Enum
    Private Property Estado() As EstadoEnum
        Get
            Return System.Enum.Parse(GetType(EstadoEnum), Me.ViewState("Estado"))
        End Get
        Set(ByVal Value As EstadoEnum)
            Me.ViewState.Add("Estado", Value.ToString())

            cmdAcepta.Visible = (Value = EstadoEnum.Cabecera)
            pnlCuerpo.Visible = Not cmdAcepta.Visible
            cmdCanCab.Visible = cmdAcepta.Visible
            chkRenapa.Enabled = cmdAcepta.Visible
            cmbRenapa.Enabled = cmdAcepta.Visible
            txtSalExt.Enabled = cmdAcepta.Visible
            'cmbProced.Enabled = cmdAcepta.Visible
            lnkProcedeFind.Visible = cmdAcepta.Visible
            cmbDestin.Enabled = cmdAcepta.Visible
            txtObserv.Enabled = cmdAcepta.Visible
            txtCantid.Enabled = cmdAcepta.Visible

            If Helper.SessionKey(Helper.Keys.EligeProductor) Then
                If cmdAcepta.Visible Then
                    chkInePro.Enabled = True
                    txtNroCui.Enabled = Not chkInePro.Checked
                    txtNomPro.ReadOnly = Not chkInePro.Checked
                    litEnter.Visible = True
                Else
                    txtNroCui.Enabled = False
                    chkInePro.Enabled = False
                    txtNomPro.ReadOnly = True
                End If
                txtNroCui.Visible = True
                chkInePro.Visible = True
            Else
                txtNroCui.Visible = False
                chkInePro.Visible = False
                lblNroCUI.Visible = False
                lblBusca.Visible = False
                litEnter.Visible = False
                txtNomPro.ReadOnly = True
            End If
        End Set
    End Property

    Private Enum ActionEnum
        Adding = 0
        Updating = 1
        Viewing = 2
    End Enum
    Private Property Action() As ActionEnum
        Get
            Return System.Enum.Parse(GetType(ActionEnum), Me.ViewState("Action"))
        End Get
        Set(ByVal Value As ActionEnum)
            ViewState.Add("Action", Value.ToString())
        End Set
    End Property

    Private Property FecDesde() As String
        Get
            Return Me.ViewState("FecDesde")
        End Get
        Set(ByVal Value As String)
            Me.ViewState.Add("FecDesde", Value)
        End Set
    End Property
    Private Property FecHasta() As String
        Get
            Return Me.ViewState("FecHasta")
        End Get
        Set(ByVal Value As String)
            Me.ViewState.Add("FecHasta", Value)
        End Set
    End Property

    Private Property UpdatingKey() As String
        Get
            Return Me.ViewState("CurrentKey")
        End Get
        Set(ByVal Value As String)
            Me.ViewState.Add("CurrentKey", Value)
        End Set
    End Property

    Private Property ExisteSalaExtraccion() As Boolean
        Get
            Return ViewState("ExisteSalaExtraccion")
        End Get
        Set(ByVal Value As Boolean)
            ViewState.Add("ExisteSalaExtraccion", Value)
        End Set
    End Property
#End Region

    Private Sub CargarDatos(ByVal Clave As String)
        Dim oLote As LoteInfo = General.LoteLeer(Clave)
        With oLote
            litFecPed.Text = .FecPed
            litProduc.Text = String.Format("{0} - {1}", .Produc.Codigo, .Produc.Nombre)
            litVendCode.Text = .Vended.Codigo
            litVendName.Text = .Vended.Nombre

            Dim renapa As String() = .Renapa.Split("-")
            txtCtaPro.Text = .Produc.Codigo
            txtNomPro.Text = .Produc.Nombre
            chkRenapa.Checked = .Propio
            chkMEnPro.Checked = .MEnPro
            cmbRenapa.SelectedValue = renapa(0)
            txtCodRen.Text = renapa(1)
            txtSalExt.Text = .SalExt
            txtAnoExt.Text = .AnoExt
            txtLotExt.Text = .LotExt.ToString()
            'cmbProced.SelectedValue = .Proced.Codigo
            'cmbDestin.SelectedValue = .Destin.Codigo
            txtProcedeCodigo.Text = .Proced.Codigo
            txtProcedeNombre.Text = .Proced.Nombre
            txtObserv.Text = .Observ
            txtCantid.Text = .Tambor
            tblTambor.Rows(0).Cells(1).Text = .NroLot
        End With

        'En modificaciones no se permite cambiar la cantidad
        txtCantid.Enabled = False

        'Muestro los tambores
        Dim oTambor() As TamborInfo = General.LoteLeerTambores(Clave, oLote.Tambor)
        For i As Integer = 0 To oTambor.Length - 1
            Dim row As Integer = i + 2
            tblTambor.Rows(row).Cells(0).Text = oTambor(i).Numero
            CType(tblTambor.Rows(row).Cells(1).Controls(0), TextBox).Text = "0"
            CType(tblTambor.Rows(row).Cells(2).Controls(0), TextBox).Text = oTambor(i).Observ
            If (Action = ActionEnum.Viewing) Then
                CType(tblTambor.Rows(row).Cells(2).Controls(0), TextBox).ReadOnly = True
            End If
            tblTambor.Rows(row).Visible = True
        Next i
        pnlCuerpo.Visible = True
        cmdAcepta.Visible = False
        cmdCanCab.Visible = cmdAcepta.Visible
    End Sub
    Private Sub ControlesBindear()
        If cmbRenapa.Items.Count = 0 Then ComboBindear(cmbRenapa, ProvinciasObtener())
        'If cmbProced.Items.Count = 0 Then ComboBindear(cmbProced, ProcedenciasObtener(""))
        If cmbDestin.Items.Count = 0 Then
            ComboBindear(cmbDestin, DestinosObtener())
            Dim i As ListItem = cmbDestin.Items.FindByValue(Helper.CfgRead(Helper.ConfigKeys.DefaultPlanta))
            If Not i Is Nothing Then i.Selected = True
        End If
    End Sub
    Private Sub ComboBindear(ByVal combo As DropDownList, ByVal rdr As IDataReader)
        If plError Then
            Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
        Else
            combo.DataSource = rdr
            combo.DataTextField = rdr.GetName(1)
            combo.DataValueField = rdr.GetName(0)
            combo.DataBind()
            rdr.Close()
            rdr.Dispose()
        End If
    End Sub
    Private Sub DatosAutomaticosCargar()
        txtCantid.Text = "1"
        litFecPed.Text = Date.Today.ToShortDateString()
        litProduc.Text = String.Format("{0} - {1}", _
            Helper.CfgRead(Helper.ConfigKeys.CodigoMiel), _
            Helper.CfgRead(Helper.ConfigKeys.NombreMiel))
        litVendCode.Text = Helper.SessionKey(Helper.Keys.VendedorCode)
        litVendName.Text = Helper.SessionKey(Helper.Keys.VendedorName)
        txtCtaPro.Text = Helper.SessionKey(Helper.Keys.ProductorCode)
        txtNomPro.Text = Helper.SessionKey(Helper.Keys.ProductorName)
    End Sub
    Private Sub ImpresionPreparar(ByVal Lote As LoteInfo, ByVal Tambores As TamborInfo())
        'Para la impresion de codigos de barras en hojas de tamaño 14x21 probar con las sig. fuentes y tamaños:
        'fuente:IntHrP72DmTt; tamaño=250
        'fuente:IntHrP72DlTt; tamaño=250
        'fuente:IntHrP60DmTt; tamaño=250
        'fuente:IntHrP60DlTt; tamaño=250
        'Todas generan codigos de barras de igual altura pero el ancho de las barras varias de una a otra
        'siendo las Dl mas gruesas que las Dm y las 60 mas gruesas que las 72.

        'Lote.ExisSE = ExisteSalaExtraccion
        'hdnPrintInfo.Value = General.ImpresionPreparar(Lote, Tambores)
        'hdnPathRaiz.Value = Helper.CfgRead(Helper.ConfigKeys.PathRaiz)
        'lblMensaje.Visible = True
        'hdnImprim.Value = TO_PRINT

        Lote.ExisSE = ExisteSalaExtraccion
        hdnPrintInfo.Value = CrystalHelper.EtiquetasImprimir(Lote, Tambores)
        hdnPathRaiz.Value = Helper.CfgRead(Helper.ConfigKeys.PathRaiz)
        'lblMensaje.Visible = True
        hdnImprim.Value = TO_PRINT
        ActionsAfterPrint()
    End Sub
    Private Sub LimpiarControles()
        chkRenapa.Checked = True
        txtCodRen.Text = String.Empty
        txtSalExt.Text = String.Empty
        txtObserv.Text = String.Empty
        txtNroCui.Text = String.Empty
        txtCantid.Text = "1"
        lblErrSal.Visible = False
        chkInePro.Checked = False
    End Sub
    Private Sub ConsultaPedidosRetornar()
        Response.Redirect(String.Format( _
            "ConsultaPedidos.aspx?CtaProd={0}&FecDesde={1}&FecHasta={2}", _
            txtCtaPro.Text, FecDesde, FecHasta), True)
    End Sub
    Private Sub ActionsAfterPrint()
        If Action = ActionEnum.Updating Then
            ConsultaPedidosRetornar()
        Else
            'hdnImprim.Value = NO_ACTION
            lblMensaje.Visible = False
            LimpiarControles()
            DatosAutomaticosCargar()
            Estado = EstadoEnum.Cabecera
        End If
    End Sub

#Region "Validacion"
    Private Function CabeceraValidar() As Boolean
        Dim lErr As Boolean = Not Page.IsValid()

        If Not IsRenapaOk() Then lErr = True
        'If Not IsCantidadOk() Then lErr = True
        If Not IsProductorOk() Then lErr = True

        If (txtLotExt.Text.Length > 0) Then
            If (Not IsNumeric(txtLotExt.Text)) Then
                lblErrLotExt.Visible = True
                lErr = True
            End If
        End If

        If txtSalExt.Text.Length = 0 Then
            lblErrSal.Text = "Debe indicar una sala de extracción"
            lblErrSal.Visible = True
            lErr = True
        Else
            If SalaExtraccionExiste(txtSalExt.Text) Then
                ExisteSalaExtraccion = True
                lblErrSal.Visible = False
            Else
                ExisteSalaExtraccion = False
                lblErrSal.Text = "Sala de extracción inexistente"
                lblErrSal.Visible = True
            End If
        End If
        CabeceraValidar = Not lErr
    End Function
    Private Function IsProductorOk() As Boolean
        lblErrPro.Visible = False
        If chkInePro.Checked Then
            If txtNomPro.Text = String.Empty Then
                lblErrPro.Visible = True
                lblErrPro.Text = "Debe indicar el nombre del productor"
            Else
                txtCtaPro.Text = Helper.CfgRead(Helper.ConfigKeys.CuentaProductorInex)
            End If
        Else
            If (chkInePro.Visible AndAlso chkInePro.Checked AndAlso txtNroCui.Text = String.Empty) OrElse _
                Not IsNumeric(txtCtaPro.Text) OrElse CLng(txtCtaPro.Text) < 1 Then
                lblErrPro.Text = "Debe indicar un productor"
                lblErrPro.Visible = True
            End If
        End If
        Return Not lblErrPro.Visible
    End Function
    'Private Function IsCantidadOk() As Boolean
    '    lblErrCan.Visible = False
    '    If IsNumeric(txtCantid.Text) Then
    '        If CInt(txtCantid.Text) < 1 Or CInt(txtCantid.Text) > 10 Then
    '            lblErrCan.Text = "La cantidad de tambores supera la cantidad máxima permitida o " & _
    '                "no alcanza el mínimo necesario"
    '            lblErrCan.Visible = True
    '        End If
    '    Else
    '        lblErrCan.Text = "La cantidad de tambores no es válida"
    '        lblErrCan.Visible = True
    '    End If
    '    Return Not lblErrCan.Visible
    'End Function
    Private Function IsRenapaOk() As Boolean
        lblCod.Visible = False
        If Not IsNumeric(txtCodRen.Text) OrElse CInt(txtCodRen.Text) < 1 Then
            lblCod.Text = "El codigo de Renapa debe ser un numero entero mayor a 1."
            lblCod.Visible = True
        Else
            Dim cSql As String = String.Format( _
                "SELECT nvl(abrevi,0) " & _
                "FROM Tb_Provi " & _
                "WHERE codpro='{0}'", cmbRenapa.SelectedValue)
            Dim oDB As New BSC.Data.DBTarea
            Dim nCod As Integer = oDB.GetValue(cSql)
            If oDB.HuboErrores Then
                plError = True
                poError = oDB.ErrorInfo
                Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
            End If

            If nCod = 0 Then
                lblCod.Text = "El codigo de Renapa de la provincia seleccionada no se encuentra definido." & cmbRenapa.SelectedValue & "..."
                lblCod.Visible = True
            Else
                If CInt(txtCodRen.Text) > nCod Then
                    lblCod.Text = String.Format("El codigo de Renapa para la provincia seleccionada debe ser menor o igual a {0}", nCod)
                    lblCod.Visible = True
                End If
            End If
        End If
        Return Not lblCod.Visible
    End Function
#End Region

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub

    'NOTA: el Diseñador de Web Forms necesita la siguiente declaración del marcador de posición.
    'No se debe eliminar o mover.
    Private designerPlaceholderDeclaration As System.Object
    Protected WithEvents pnlCabece As System.Web.UI.WebControls.Panel
    Protected WithEvents pnlCuerpo As System.Web.UI.WebControls.Panel
    Protected WithEvents txtObserv As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtCantid As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtCtaPro As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtNomPro As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtSalExt As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtCodRen As System.Web.UI.WebControls.TextBox
    Protected WithEvents lnkProSel As System.Web.UI.WebControls.HyperLink
    Protected WithEvents txtNroCui As System.Web.UI.WebControls.TextBox
    Protected WithEvents chkMEnPro As System.Web.UI.WebControls.CheckBox
    Protected WithEvents chkRenapa As System.Web.UI.WebControls.CheckBox
    Protected WithEvents litVendCode As System.Web.UI.WebControls.Literal
    Protected WithEvents litEnter As System.Web.UI.WebControls.Literal
    Protected WithEvents cmbRenapa As System.Web.UI.WebControls.DropDownList
    Protected WithEvents cmdGrabar As System.Web.UI.WebControls.Button
    Protected WithEvents chkInePro As System.Web.UI.WebControls.CheckBox
    Protected WithEvents cmbProced As System.Web.UI.WebControls.DropDownList
    Protected WithEvents cmbDestin As System.Web.UI.WebControls.DropDownList
    Protected WithEvents cmdAcepta As System.Web.UI.WebControls.Button
    Protected WithEvents cmdCanCab As System.Web.UI.WebControls.Button
    Protected WithEvents cmdCancel As System.Web.UI.WebControls.Button
    Protected WithEvents cmdVolver As System.Web.UI.WebControls.Button
    Protected WithEvents lblErrPro As System.Web.UI.WebControls.Label
    Protected WithEvents lblErrSal As System.Web.UI.WebControls.Label
    Protected WithEvents lblMensaje As System.Web.UI.WebControls.Label
    Protected WithEvents lblCod As System.Web.UI.WebControls.Label
    Protected WithEvents lblNroCUI As System.Web.UI.WebControls.Label
    Protected WithEvents lblBusca As System.Web.UI.WebControls.Label
    Protected WithEvents hdnImprim As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnPathRaiz As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnPrintInfo As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnTambores As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents litVendName As System.Web.UI.WebControls.Literal
    Protected WithEvents litFecPed As System.Web.UI.WebControls.Literal
    Protected WithEvents litProduc As System.Web.UI.WebControls.Literal
    Protected WithEvents tblTambor As System.Web.UI.WebControls.Table
    Protected WithEvents tblCabece As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents lnkProcedeFind As System.Web.UI.WebControls.HyperLink
    Protected WithEvents txtProcedeCodigo As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtProcedeNombre As System.Web.UI.WebControls.TextBox

    Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
        'CODEGEN: el Diseñador de Web Forms requiere esta llamada de método
        'No la modifique con el editor de código.
        InitializeComponent()
    End Sub

#End Region

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        If IsPostBack Then
            If hdnImprim.Value = PRINTED Then ActionsAfterPrint()
        Else
            If (Request("Modificacion") = String.Empty And Request("Consulta") = String.Empty) Then
                Action = ActionEnum.Adding
                hdnImprim.Value = NO_ACTION
            Else
                If (Request("Consulta") <> String.Empty) Then
                    Action = ActionEnum.Viewing
                Else
                    Action = ActionEnum.Updating
                End If
                cmdVolver.Visible = False
                hdnImprim.Value = TO_VALID
                UpdatingKey = Request("Clave")
                FecDesde = Request("FecDesde")
                FecHasta = Request("FecHasta")
            End If
            ControlesBindear()
            DatosAutomaticosCargar()
            Estado = EstadoEnum.Cabecera
            If (Action <> ActionEnum.Adding) Then
                CargarDatos(UpdatingKey)
            End If
        End If
    End Sub
    Private Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
        If (Action = ActionEnum.Viewing) Then
            cmdAcepta.Visible = False
            cmdGrabar.Visible = False
            lnkProcedeFind.Visible = False
            lnkProSel.Visible = False
            chkInePro.Visible = False
            txtNroCui.Visible = False
            txtNomPro.ReadOnly = True
            txtCtaPro.ReadOnly = True
            chkRenapa.Enabled = False
            cmbRenapa.Enabled = False
            txtCodRen.ReadOnly = True
            txtSalExt.ReadOnly = True
            chkMEnPro.Enabled = False
            txtProcedeCodigo.ReadOnly = True
            txtProcedeNombre.ReadOnly = True
            cmbDestin.Enabled = False
            txtObserv.ReadOnly = True
            txtCantid.ReadOnly = True
        End If
    End Sub
    Private Sub cmdAcepta_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdAcepta.Click
        If CabeceraValidar() Then
            tblTambor.Rows(0).Cells(1).Text = LoteObtenerNumeracion(Helper.SessionKey(Helper.Keys.VendedorCode))
            For nInd As Integer = 0 To CInt(txtCantid.Text) - 1
                tblTambor.Rows(nInd + 2).Cells(0).Text = TamborObtenerNumeracion.ToString
                CType(tblTambor.Rows(nInd + 2).Cells(1).Controls(0), TextBox).Text = "0"
                tblTambor.Rows(nInd + 2).Visible = True
            Next nInd
            Estado = EstadoEnum.Tambores
        End If
    End Sub
    Private Sub cmdCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdCancel.Click
        If Action = ActionEnum.Adding Then
            Estado = EstadoEnum.Cabecera
        Else
            ConsultaPedidosRetornar()
        End If
    End Sub
    Private Sub cmdGrabar_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdGrabar.Click
        Dim Lote As LoteInfo

        With Lote
            If Action = ActionEnum.Updating Then
                If Not CabeceraValidar() Then
                    Exit Sub
                End If
            Else
                .FecPed = Date.Today
            End If
            .Vended.Codigo = Helper.SessionKey(Helper.Keys.VendedorCode)
            .Vended.Nombre = Helper.SessionKey(Helper.Keys.VendedorName)
            .Destin.Codigo = cmbDestin.SelectedItem.Value
            .Destin.Nombre = cmbDestin.SelectedItem.Text
            '.Proced.Codigo = cmbProced.SelectedItem.Value
            '.Proced.Nombre = cmbProced.SelectedItem.Text
            .Proced.Codigo = txtProcedeCodigo.Text
            .Proced.Nombre = txtProcedeNombre.Text
            .Produc.Codigo = txtCtaPro.Text
            .Produc.Nombre = txtNomPro.Text
            .NroLot = tblTambor.Rows(0).Cells(1).Text
            .Observ = txtObserv.Text
            .Propio = chkRenapa.Checked
            .Renapa = String.Format("{0}-{1}", cmbRenapa.SelectedItem.Value, txtCodRen.Text)
            .SalExt = txtSalExt.Text
            .AnoExt = txtAnoExt.Text
            If (txtLotExt.Text.Trim() <> vbNullString AndAlso IsNumeric(txtLotExt.Text)) Then
                .LotExt = Convert.ToInt32(txtLotExt.Text)
            End If
            .Tambor = txtCantid.Text
            .MEnPro = chkMEnPro.Checked
            .DigPro = chkInePro.Checked
        End With
        Dim Tambores(CInt(txtCantid.Text) - 1) As TamborInfo
        Dim oCells As TableCellCollection
        For nInd As Integer = 0 To CInt(txtCantid.Text) - 1
            oCells = tblTambor.Rows(nInd + 2).Cells
            With Tambores(nInd)
                .Kilos = CInt(CType(oCells(1).Controls(0), TextBox).Text)
                .Numero = oCells(0).Text
                .Observ = CType(oCells(2).Controls(0), TextBox).Text
            End With
        Next nInd

        If Action = ActionEnum.Updating Then
            If General.LoteActualizar(Lote, Tambores, UpdatingKey) Then
                ImpresionPreparar(Lote, Tambores)
            Else
                Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
            End If
        Else
            If General.LoteGrabar(Lote, Tambores) Then
                ImpresionPreparar(Lote, Tambores)
            Else
                Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
            End If
        End If
    End Sub
    Private Sub cmdCanCab_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdCanCab.Click
        Call LimpiarControles()
    End Sub
    Private Sub cmdVolver_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdVolver.Click
        Response.Redirect(Helper.Url(Helper.pages.MainMenu))
    End Sub
End Class


