Public Class ConfirmaPedidos
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents cmdBuscar As System.Web.UI.WebControls.Button
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents ifmDatos As System.Web.UI.HtmlControls.HtmlGenericControl
    Protected WithEvents ddEstado As System.Web.UI.WebControls.DropDownList
    Protected WithEvents txtDesFec As System.Web.UI.WebControls.TextBox
    Protected WithEvents txtHasFec As System.Web.UI.WebControls.TextBox
    Protected WithEvents lnkSAllSi As System.Web.UI.WebControls.HyperLink
    Protected WithEvents lnkSAllNo As System.Web.UI.WebControls.HyperLink
    Protected WithEvents lnkAcepta As System.Web.UI.WebControls.LinkButton
    Protected WithEvents hdnClaves As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents cmdVolver As System.Web.UI.WebControls.Button

    'NOTA: el Diseñador de Web Forms necesita la siguiente declaración del marcador de posición.
    'No se debe eliminar o mover.
    Private designerPlaceholderDeclaration As System.Object

    Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
        'CODEGEN: el Diseñador de Web Forms requiere esta llamada de método
        'No la modifique con el editor de código.
        InitializeComponent()
    End Sub

#End Region

    Private Const BODY_URL As String = "ConfirmaPedidosBody.aspx?Estado={0}&DesFec={1}&HasFec={2}"

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        lnkSAllSi.Attributes.Add("onClick", "vbscript:ChangeSelection true")
        lnkSAllNo.Attributes.Add("onClick", "vbscript:ChangeSelection false")
        lnkAcepta.Attributes.Add("onClick", "vbscript:WriteSelection")
        If Not IsPostBack Then
            txtDesFec.Text = Date.Today()
            txtHasFec.Text = Date.Today()
        End If
    End Sub

    Private Sub cmdBuscar_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdBuscar.Click
        If Not IsDate(txtDesFec.Text) Then txtDesFec.Text = String.Empty
        If Not IsDate(txtHasFec.Text) Then txtHasFec.Text = String.Empty
        ifmDatos.Attributes("src") = String.Format(BODY_URL, ddEstado.SelectedValue, txtDesFec.Text, txtHasFec.Text)
        ifmDatos.Visible = True
    End Sub

    Private Sub cmdVolver_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles cmdVolver.Click
        Response.Redirect(Helper.Url(Helper.pages.MainMenu))
    End Sub

    Private Sub lnkAcepta_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles lnkAcepta.Click
        If hdnClaves.Value.Length() <> 0 Then
            If Not LoteConfirmar(hdnClaves.Value) Then Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
            hdnClaves.Value = String.Empty
            cmdBuscar_Click(sender, e)
        End If
    End Sub
End Class
