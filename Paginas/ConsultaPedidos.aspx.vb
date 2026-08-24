Public Class ConsultaPedidos
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents cmdBuscar As System.Web.UI.WebControls.Button
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents ifmDatos As System.Web.UI.HtmlControls.HtmlGenericControl
    Protected WithEvents txtCtaPro As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtNomPro As System.Web.UI.WebControls.TextBox
    Protected WithEvents lnkProSel As System.Web.UI.WebControls.HyperLink
    Protected WithEvents cmdVolver As System.Web.UI.WebControls.Button
    Protected WithEvents txtFecDesde As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtFecHasta As System.Web.UI.WebControls.TextBox
    Protected WithEvents litProVen As System.Web.UI.WebControls.Literal

    'NOTA: el Diseñador de Web Forms necesita la siguiente declaración del marcador de posición.
    'No se debe eliminar o mover.
    Private designerPlaceholderDeclaration As System.Object

    Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
        'CODEGEN: el Diseñador de Web Forms requiere esta llamada de método
        'No la modifique con el editor de código.
        InitializeComponent()
    End Sub

#End Region

    Private Const BODY_URL As String = "ConsultaPedidosBody.aspx?CtaProd={0}&FecDesde={1}&FecHasta={2}"

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        ifmDatos.Visible = False
        If Not IsPostBack Then
            txtCtaPro.Text = Helper.SessionKey(Helper.Keys.ProductorCode)
            txtNomPro.Text = Helper.SessionKey(Helper.Keys.ProductorName)
            If Helper.SessionKey(Helper.Keys.EligeProductor) Then
                litProVen.Text = "Vendedor"
            End If
            If Request.QueryString.Count > 0 Then
                txtFecDesde.Text = Request("FecDesde")
                txtFecHasta.Text = Request("FecHasta")
                Call cmdBuscar_Click(sender, e)
            End If
        End If
        If (txtFecDesde.Text.Length = 0) Then
            txtFecDesde.Text = New DateTime(DateTime.Now.Year, DateTime.Now.Month, 1).ToShortDateString()
        End If
        If (txtFecHasta.Text.Length = 0) Then
            txtFecHasta.Text = DateTime.Now.ToShortDateString()
        End If
    End Sub
    Private Sub cmdBuscar_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdBuscar.Click
        ifmDatos.Attributes("src") = String.Format(BODY_URL, txtCtaPro.Text, txtFecDesde.Text, txtFecHasta.Text)
        ifmDatos.Visible = True
    End Sub
    Private Sub cmdVolver_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdVolver.Click
        Response.Redirect(Helper.Url(Helper.pages.MainMenu))
    End Sub
End Class
