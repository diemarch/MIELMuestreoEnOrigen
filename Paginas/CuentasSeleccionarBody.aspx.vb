Public Class CuentasSeleccionarBody
    Inherits System.Web.UI.Page

    Private Sub DatosCargar(ByVal Nombre As String)
        Dim oReader As IDataReader = General.GetCuentasList(Nombre)
        If plError Then Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)

        Dim cNam As String
        Do While oReader.Read
            cNam = Replace(Trim(oReader("Nombre")), """", "")
            cNam = Replace(cNam, "'", "")

            Dim oRow As HtmlTableRow = Helper.CreateTableRow()
            'Columna Nombre
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(0).InnerHtml = String.Format( _
                "<a href=""#"" onclick=""vbscript:Selecciona {0}, '{1}'"">{1}</a>", _
                oReader("Cuenta"), cNam)

            'Columna Cuenta
            oRow.Cells.Add(New HtmlTableCell)
            oRow.Cells(1).Align = "right"
            oRow.Cells(1).InnerText = oReader("Cuenta")

            tblDatos.Rows.Add(oRow)
        Loop
        oReader.Close()
        oReader.Dispose()
    End Sub

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable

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
        DatosCargar(Request("Nombre").Trim.ToUpper)
    End Sub
End Class
