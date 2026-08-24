Public Class CuentasSeleccionar
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents txtNombre As System.Web.UI.WebControls.TextBox
    Protected WithEvents Form1 As System.Web.UI.HtmlControls.HtmlForm
    Protected WithEvents cmdBuscar As System.Web.UI.WebControls.Button
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents ifmDatos As System.Web.UI.HtmlControls.HtmlGenericControl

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
        If Not IsPostBack Then
            Dim cName As String = Request("Nombre")

            If cName = "" Then
                ifmDatos.Visible = False
            Else
                txtNombre.Text = cName.Trim()
                cmdBuscar_Click(sender, e)
            End If
        End If
    End Sub

    Private Sub cmdBuscar_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles cmdBuscar.Click
        ifmDatos.Attributes("src") = String.Format("CuentasSeleccionarBody.aspx?Nombre={0}", txtNombre.Text)
        ifmDatos.Visible = True
    End Sub
End Class
