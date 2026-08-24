Imports BSC.Data

Public Class VendedorInternoSeleccionar
    Inherits System.Web.UI.Page

    Private Function InternalUsers() As IDataReader
        Dim oData As New DBTarea

        Dim cSql As String = _
            "SELECT Usuario, Nombre, Valores, DECODE( b.D_No, 601, 0, 1 ) EligeProd " & _
            "FROM ACAClave a, A_Access b " & _
            "WHERE UPPER(Trim(a.Usuario)) = b.U_No " & _
            "AND b.D_No IN( 601, 603 ) " & _
            "ORDER BY Nombre "

        oData.SetConnectionInfo(Configuracion.GetConfig("ServerName"), _
            Configuracion.GetConfig("Secur_ConnectionString"), _
            Configuracion.GetConfig("Secur_UserName"), _
            Configuracion.GetConfig("Secur_pwd"))

        Dim oReader As IDataReader = oData.GetDataReader(cSql)
        If oData.HuboErrores Then
            poError = oData.ErrorInfo
            oData.Dispose()
            Response.Redirect(Helper.Url(Helper.pages.ErrorMostrar), True)
        Else
            Return oReader
        End If
    End Function
    Private Function GetCuentasList(ByVal Filtros As String) As String
        Return Filtros.Replace("|", ", ")
    End Function

    Private Sub TablaCargar()
        Dim oUsers As IDataReader = InternalUsers()
        Do While oUsers.Read()
            Dim cCode As String = oUsers("Usuario")
            Dim cName As String = oUsers("Nombre")
            Dim nEPro As Integer = oUsers("EligeProd")

            CreateUserInternalRow(cCode, cName)

            If Not oUsers.IsDBNull(oUsers.GetOrdinal("Valores")) Then
                Dim cList As String = CStr(oUsers("valores"))
                Dim rdr As IDataReader = General.UserCuentasList(cList.Replace("|", ", "))
                If plError Then Helper.Redirect(Helper.pages.ErrorMostrar, True)

                Dim nPos As Integer = rdr.GetOrdinal("Nombre")
                Dim cNam As String

                Do While rdr.Read()
                    If rdr.IsDBNull(nPos) Then
                        cNam = String.Empty
                    Else
                        cNam = rdr.GetString(nPos).Replace(Chr(34), "")
                    End If

                    Dim oRow As HtmlTableRow = Helper.CreateTableRow()
                    oRow.Cells.Add(New HtmlTableCell)
                    oRow.Cells(0).InnerHtml = "&nbsp;"

                    oRow.Cells.Add(New HtmlTableCell)
                    oRow.Cells(1).InnerHtml = String.Format( _
                        "<a href=""#"" onclick=""vbscript:Elegir '{0}', '{1}', '{2}', '{3}', '{4}', {5}"">{2}</a>", _
                        cCode, cName, rdr("Cuenta"), cNam, cList, nEPro)
                    oRow.Cells(0).Align = "left"

                    oRow.Cells.Add(New HtmlTableCell)
                    oRow.Cells(2).InnerText = rdr("Nombre")

                    tblDatos.Rows.Add(oRow)
                Loop
                rdr.Close()
                rdr.Dispose()
            End If
            Dim oTR As New HtmlTableRow
            oTR.Cells.Add(New HtmlTableCell)
            oTR.Cells(0).InnerHtml = "&nbsp;"
            oTR.Cells(0).ColSpan = 4
        Loop
        oUsers.Close()
        oUsers.Dispose()
    End Sub

    Private Sub CreateUserInternalRow(ByRef code As String, ByRef name As String)
        Dim oCell = New HtmlTableCell
        oCell.InnerHtml = String.Format("<b>{0} ( {1} )</b>", name, code)
        oCell.ColSpan = 3
        oCell.Attributes.Add("Class", "tdgrisclaro ")

        Dim oRow = Helper.CreateTableRow()
        oRow.Cells.Add(oCell)
        tblDatos.Rows.Add(oRow)
    End Sub

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents hdnUserCode As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnUserName As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnVendCode As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnVendName As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents tblDatos As System.Web.UI.HtmlControls.HtmlTable
    Protected WithEvents hdnUserList As System.Web.UI.HtmlControls.HtmlInputHidden
    Protected WithEvents hdnEligProd As System.Web.UI.HtmlControls.HtmlInputHidden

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
        If IsPostBack Then
            Helper.SessionKey(Helper.Keys.CuentaCode) = hdnUserCode.Value
            Helper.SessionKey(Helper.Keys.CuentaName) = hdnUserName.Value
            Helper.SessionKey(Helper.Keys.VendedorCode) = hdnVendCode.Value
            Helper.SessionKey(Helper.Keys.VendedorName) = hdnVendName.Value
            Helper.SessionKey(Helper.Keys.ProductorCode) = hdnVendCode.Value
            Helper.SessionKey(Helper.Keys.ProductorName) = hdnVendName.Value
            Helper.SessionKey(Helper.Keys.CuentasList) = hdnUserList.Value
            Helper.SessionKey(Helper.Keys.EligeProductor) = (hdnEligProd.Value = "1")
            Helper.SessionKey(Helper.Keys.EligeCuentas) = (hdnUserList.Value.Split("|").Length > 1)
            Helper.Redirect(Helper.pages.OnlyMenu)
        Else
            TablaCargar()
        End If
    End Sub
End Class
