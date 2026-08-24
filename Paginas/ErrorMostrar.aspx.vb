Imports BSC.Data

Public Class ErrorMostrar
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents pnlInfAdi As System.Web.UI.WebControls.Panel
    Protected WithEvents tblInfAdi As System.Web.UI.HtmlControls.HtmlTable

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
        If TypeOf (poError) Is ErrorInfo Then
            With poError
                tblDatos.Rows(2).Cells(1).InnerText = .Titulo
                tblDatos.Rows(3).Cells(1).InnerText = .Mensaje

                Select Case .TipoError
                    Case OrigenError.NoDeterminado
                        tblDatos.Rows(1).Cells(1).InnerText = "No determinado"
                        tblInfAdi.Rows(1).Cells(0).InnerHtml = .ToString
                        pnlInfAdi.Visible = True

                    Case OrigenError.EnReglas
                        tblDatos.Rows(1).Cells(1).InnerText = "Reglas de Validación"

                        Dim oTex As New System.Text.StringBuilder

                        Dim oRow As HtmlTableRow
                        For nInd As Integer = 0 To .Attributos.Count - 1
                            oTex.Append(.Attributos.Item(nInd))
                            oTex.Append("&nbsp;")
                        Next nInd
                        tblInfAdi.Rows(1).Cells(0).InnerHtml = oTex.ToString
                        pnlInfAdi.Visible = True

                    Case OrigenError.DataBase
                        tblDatos.Rows(1).Cells(1).InnerText = "Error en acceso a datos"

                        tblInfAdi.Rows(1).Cells(0).InnerHtml = .ToString
                        pnlInfAdi.Visible = True

                    Case OrigenError.Interno
                        tblDatos.Rows(1).Cells(1).InnerText = "Error interno"
                        tblInfAdi.Rows(1).Cells(0).InnerHtml = .ToString
                        pnlInfAdi.Visible = True

                    Case OrigenError.Configuracion
                        tblDatos.Rows(1).Cells(1).InnerText = "Error en configuración"
                        tblInfAdi.Rows(1).Cells(0).InnerHtml = .ToString
                        pnlInfAdi.Visible = True

                End Select
            End With
        End If
    End Sub
End Class
