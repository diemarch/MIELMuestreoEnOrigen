Public Class PedidoPrint
    Inherits System.Web.UI.Page

#Region " Código generado por el Diseñador de Web Forms "

    'El Diseñador de Web Forms requiere esta llamada.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub
    Protected WithEvents tblEtique As System.Web.UI.HtmlControls.HtmlTable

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
            'Dim Tambores() As TamborInfo = Session("Tambores")
            'Dim cTambor As String
            'Session.Remove("Tambores")

            Dim Tambores() As TamborInfo
            Dim cTambor As String

            If Request("Origen") <> "" Then
                If Request("Origen").ToUpper = "CONSULTAPEDIDOSBODY" Then
                    Dim TareaTemp As New BSC.Data.DBTarea
                    Dim strConsulta As String = String.Format( _
                                "SELECT numcorela " & _
                                "FROM MPesaje " & _
                                "WHERE numcorconc={0}", Request("Clave"))
                    Dim ReaderTemp As IDataReader = TareaTemp.GetDataReader(strConsulta)
                    Dim intTambIndice As Integer = 0

                    If TareaTemp.HuboErrores Then Response.Redirect("ErrorMostrar.aspx", True)
                    While ReaderTemp.Read
                        ReDim Preserve Tambores(intTambIndice)
                        Tambores(intTambIndice).Numero = ReaderTemp("numcorela")
                        intTambIndice += 1
                    End While
                    ReaderTemp.Close()
                    ReaderTemp.Dispose()
                End If
            Else
                Tambores = Session("Tambores")
                Session.Remove("Tambores")
            End If

            If Tambores Is Nothing Then Exit Sub


            'Para la impresion de codigos de barras en hojas de tamaño 14x21 probar con las sig. fuentes y tamaños:
            'fuente:IntHrP72DmTt; tamaño=250
            'fuente:IntHrP72DlTt; tamaño=250
            'fuente:IntHrP60DmTt; tamaño=250
            'fuente:IntHrP60DlTt; tamaño=250
            'Todas generan codigos de barras de igual altura pero el ancho de las barras varias de una a otra
            'siendo las Dl mas gruesas que las Dm y las 60 mas gruesas que las 72.
            For nInd As Integer = 0 To Tambores.Length - 1
                cTambor = CodigoBarraGenerar(Tambores(nInd).Numero)
                For nCol As Integer = 0 To 1
                    With tblEtique.Rows(nInd).Cells(nCol)
                        .Align = "center"
                        .VAlign = "center"
                        .InnerHtml = String.Format( _
                            "<font face=""IntHrP60DlTt"" size=7>{0}</font>", cTambor)
                    End With
                Next nCol
            Next nInd
        End If
    End Sub
End Class
