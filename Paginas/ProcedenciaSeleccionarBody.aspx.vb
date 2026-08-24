Public Class ProcedenciaSeleccionarBody
    Inherits System.Web.UI.Page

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
        Dim pattern As String = Request("pattern")
        If pattern <> String.Empty Then
            Dim oRdr As IDataReader = General.ProcedenciasObtener(pattern)
            Do While oRdr.Read
                Dim oRow As HtmlTableRow = Helper.CreateTableRow()
                Dim cLoc As String = Replace(Replace(Trim(oRdr("Nombre")), """", ""), "'", "")

                'Columna Nombre
                oRow.Cells.Add(New HtmlTableCell)
                oRow.Cells(0).InnerHtml = String.Format( _
                    "<a href=""#"" onclick=""vbscript:Selecciona '{0}', '{1}'"">{1}</a>", oRdr("Codigo"), cLoc)
                'Columna Código
                'Dim cCodigo As String = CType(oRdr("Codigo"), String)
                oRow.Cells.Add(New HtmlTableCell)
                oRow.Cells(1).Align = "right"
                'oRow.Cells(1).InnerText = cCodigo.Substring(0, 6) & "-" & cCodigo.Substring(6)
                oRow.Cells(1).InnerText = CType(oRdr("Codigo"), String)
                tblDatos.Rows.Add(oRow)
            Loop
            oRdr.Close()
            oRdr.Dispose()
        End If

    End Sub

End Class
