Public Class MainMenu
    Inherits System.Web.UI.UserControl

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents lnkSelOpe As System.Web.UI.WebControls.HyperLink
    Protected WithEvents lnkSelVen As System.Web.UI.WebControls.HyperLink
    Protected WithEvents lnkConfir As System.Web.UI.WebControls.HyperLink
    Protected WithEvents lnkConPed As System.Web.UI.WebControls.HyperLink
    Protected WithEvents tdConsultaPedido As System.Web.UI.HtmlControls.HtmlTableCell
    Protected WithEvents tdConfirmaPedido As System.Web.UI.HtmlControls.HtmlTableCell
    Protected WithEvents tdCambiaVendedor As System.Web.UI.HtmlControls.HtmlTableCell
    Protected WithEvents tdCargaPedido As System.Web.UI.HtmlControls.HtmlTableCell
    Protected WithEvents tdCambiaUsuario As System.Web.UI.HtmlControls.HtmlTableCell
    Protected WithEvents litUser As System.Web.UI.WebControls.Literal
    Protected WithEvents lnkCarPed As System.Web.UI.WebControls.HyperLink
    Protected WithEvents Image1 As System.Web.UI.WebControls.Image
    Protected WithEvents Image2 As System.Web.UI.WebControls.Image
    Protected WithEvents Image3 As System.Web.UI.WebControls.Image
    Protected WithEvents Image4 As System.Web.UI.WebControls.Image
    Protected WithEvents Image5 As System.Web.UI.WebControls.Image

    'NOTA: el Diseñador de Web Forms necesita la siguiente declaración del marcador de posición.
    'No se debe eliminar o mover.
    Private designerPlaceholderDeclaration As System.Object

    Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
        'CODEGEN: el Diseñador de Web Forms requiere esta llamada de método
        'No la modifique con el editor de código.
        InitializeComponent()
    End Sub

#End Region

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        litUser.Text = Helper.SessionKey(Helper.Keys.CuentaName)
        lnkSelVen.Enabled = Helper.SessionKey(Helper.Keys.EligeCuentas)
        lnkSelOpe.Enabled = Helper.SessionKey(Helper.Keys.EligeVendedor)
        If Helper.SessionKey(Helper.Keys.ProductorCode) = String.Empty Then
            lnkCarPed.Enabled = False
            lnkConPed.Enabled = False
            lnkConfir.Enabled = False
        End If
        Dim curPag As Helper.pages = Helper.pages.OnlyMenu
        Try
            curPag = System.Enum.Parse(GetType(Helper.pages), Me.NamingContainer.GetType().Name.Replace("_aspx", String.Empty))
            Select Case curPag
                Case Helper.pages.PedidoABM : tdCargaPedido.Attributes.Add("class", "menuresaltado")
                Case Helper.pages.ConfirmaPedidos : tdConfirmaPedido.Attributes.Add("class", "menuresaltado")
                Case Helper.pages.ConsultaPedidos : tdConsultaPedido.Attributes.Add("class", "menuresaltado")
                Case Helper.pages.VendedorSeleccionar : tdCambiaVendedor.Attributes.Add("class", "menuresaltado")
                Case Helper.pages.VendedorInternoSeleccionar : tdCambiaUsuario.Attributes.Add("class", "menuresaltado")
            End Select
        Catch ex As Exception
        End Try
    End Sub
End Class
