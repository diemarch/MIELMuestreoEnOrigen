<%@ Register TagPrefix="uc1" TagName="MainMenu" Src="MainMenu.ascx" %>
<%@ Page Language="vb" AutoEventWireup="false" Codebehind="PedidoABM.aspx.vb" Inherits="PedidosMiel.PedidoABM"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<TITLE>Carga de Pedidos</TITLE>
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
		<meta content="Microsoft FrontPage 6.0" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="VBScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<script language="vbscript" id="PageScript" src="../Scripts/PedidoABM.vbs">
		</script>
	</HEAD>
	<body language="javascript">
		<FORM id="Form1" method="post" runat="server">
			<uc1:mainmenu id="MainMenu1" runat="server"></uc1:mainmenu><asp:panel id="pnlCabece" runat="server" Height="232px">
				<TABLE class="DataTable" id="tblCabece" cellSpacing="1" cellPadding="1" width="100%" border="0"
					runat="server">
					<TR>
						<TD style="HEIGHT: 5px" colSpan="4" height="5"></TD>
					</TR>
					<TR>
						<TD class="tdtitulo" style="BORDER-BOTTOM: #1a326f 1px solid" colSpan="4" height="18">ACABase 
							Miel</TD>
					</TR>
					<TR>
						<TD style="WIDTH: 407px" colSpan="3">&nbsp;</TD>
						<TD align="right">
							<asp:Button id="cmdVolver" accessKey="v" tabIndex="60" runat="server" Visible="False" Text="Volver"></asp:Button></TD>
					</TR>
					<TR>
						<TD colSpan="4" height="10"></TD>
					</TR>
					<TR>
						<TD class="tdtitulo" style="BORDER-BOTTOM: #1a326f 1px solid" colSpan="4" height="18"><B>Nuevo 
								Pedido de Análisis y Cupos</B></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px" align="left" width="129">&nbsp;Fecha</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" width="20%">&nbsp;
							<asp:Literal id="litFecPed" runat="server"></asp:Literal></TD>
						<TD class="txtazul" style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif); WIDTH: 94px"
							width="94">Vendedor<STRONG> </STRONG>
						</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif); HEIGHT: 18px">
							<asp:Literal id="litVendCode" runat="server"></asp:Literal>-
							<asp:Literal id="litVendName" runat="server"></asp:Literal></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px; HEIGHT: 18px" align="left" width="129">&nbsp;Producto</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif); HEIGHT: 18px" colSpan="3">&nbsp;
							<asp:Literal id="litProduc" runat="server"></asp:Literal></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px; HEIGHT: 20px" align="left" width="129">&nbsp;Productor</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="3">
							<asp:Label id="lblBusca" runat="server" Font-Size="Smaller">Busca por CUIT/CUIL </asp:Label>
							<asp:TextBox id="txtNroCui" tabIndex="1" runat="server" Columns="12" ToolTip="Número de Cuit del Productor"
								MaxLength="12"></asp:TextBox>
							<asp:Label id="lblNroCUI" runat="server" Font-Size="Smaller">Presione la tecla TAB para buscar</asp:Label>
							<asp:Literal id="litEnter" Text="<br>" Runat="server"></asp:Literal>
							<asp:CheckBox id="chkInePro" tabIndex="1" runat="server" Text="Digita productor"></asp:CheckBox>
							<asp:TextBox id="txtNomPro" tabIndex="2" runat="server" Columns="50" ToolTip="nombre del productor"
								MaxLength="29" ReadOnly="True"></asp:TextBox>
							<asp:TextBox id="txtCtaPro" runat="server" Columns="12" ReadOnly="True"></asp:TextBox>
							<asp:HyperLink id="lnkProSel" runat="server" Visible="False" ToolTip="Selecciona un productor"
								NavigateUrl="#">Seleccionar</asp:HyperLink>
							<asp:Label id="lblErrPro" runat="server" Visible="False" Font-Bold="True" ForeColor="Red"></asp:Label></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px; HEIGHT: 21px" align="left">&nbsp;RENAPA</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" vAlign="middle" colSpan="3">
							<asp:CheckBox id="chkRenapa" tabIndex="3" runat="server" Text="Propio" Checked="True"></asp:CheckBox>&nbsp;&nbsp;&nbsp;
							<asp:DropDownList id="cmbRenapa" tabIndex="4" runat="server" Width="40%"></asp:DropDownList>
							<asp:TextBox id="txtCodRen" tabIndex="5" runat="server" MaxLength="20"></asp:TextBox>
							<asp:Label id="lblCod" runat="server" Visible="False" Font-Bold="True" ForeColor="Red" Width="100%"></asp:Label></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px; HEIGHT: 18px" align="left" width="129">&nbsp;Sala 
							Extracción</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="2">
							<asp:TextBox id="txtSalExt" tabIndex="6" runat="server" MaxLength="20"></asp:TextBox>
							<asp:RequiredFieldValidator id="rfv_txtSalExt" runat="server" Font-Bold="True" Display="Dynamic" ControlToValidate="txtSalExt"
								ErrorMessage="Debe indicar una sala de extracción"></asp:RequiredFieldValidator>
							<asp:Label id="lblErrSal" runat="server" Visible="False" Font-Bold="True" ForeColor="Red"></asp:Label></TD>
						<TD class="tdfondoc" style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif); HEIGHT: 18px"
							align="left">
							<asp:CheckBox id="chkMEnPro" tabIndex="7" runat="server" Text="Muestra tomada en la propiedad del apicultor"></asp:CheckBox></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px; HEIGHT: 18px" align="left" width="129">&nbsp;Lote 
							Extracción</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="3">
							<asp:TextBox id="txtLotExt" tabIndex="7" runat="server" MaxLength="20"></asp:TextBox>
							<asp:Label id="lblErrLotExt" runat="server" Visible="False" Font-Bold="True" ForeColor="Red"
								Width="320px">El lote de extracción indicado no es válido</asp:Label></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px; HEIGHT: 18px" align="left" width="129">&nbsp;Año&nbsp;Extracción</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="3">
							<asp:TextBox id="txtAnoExt" tabIndex="7" runat="server" MaxLength="2"></asp:TextBox>
							<asp:RequiredFieldValidator id="rfv_txtAnoExt" runat="server" Font-Bold="True" Display="Dynamic" ControlToValidate="txtAnoExt"
								ErrorMessage="Debe indicar el año de extracción"></asp:RequiredFieldValidator>
							<asp:CompareValidator id="cv_txtAnoExt" runat="server" Font-Bold="True" ControlToValidate="txtAnoExt"
								Type="Integer" Operator="DataTypeCheck">El año de extracción indicado no es válido</asp:CompareValidator></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px" align="left" width="129">&nbsp;Procedencia</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="3">
							<asp:TextBox id="txtProcedeCodigo" runat="server" ReadOnly="True" Width="80px"></asp:TextBox>
							<asp:TextBox id="txtProcedeNombre" runat="server" ReadOnly="True" Width="312px"></asp:TextBox>&nbsp;
							<asp:HyperLink id="lnkProcedeFind" runat="server" ToolTip="Busca procedencias" NavigateUrl="#">Buscar</asp:HyperLink>
							<asp:DropDownList id="cmbProced" tabIndex="8" runat="server" Visible="False" Width="80%"></asp:DropDownList></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px; HEIGHT: 23px" align="left" width="129">&nbsp;Destino</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="3" rowSpan="1">
							<asp:DropDownList id="cmbDestin" tabIndex="9" runat="server" Width="80%"></asp:DropDownList></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="WIDTH: 129px" align="left" width="129">&nbsp;Observaciones</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="3">
							<asp:TextBox id="txtObserv" tabIndex="10" runat="server" Height="34px" MaxLength="254" Width="80%"
								TextMode="MultiLine"></asp:TextBox></TD>
					</TR>
					<TR>
						<TD class="tdmenu" style="HEIGHT: 21px" vAlign="top" align="left" width="18%">&nbsp;Cant. 
							de Tambores</TD>
						<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" colSpan="3">
							<asp:TextBox id="txtCantid" tabIndex="11" runat="server" MaxLength="2">0</asp:TextBox>
							<asp:RequiredFieldValidator id="rfv_txtCantid" runat="server" Font-Bold="True" Display="Dynamic" ControlToValidate="txtCantid"
								ErrorMessage="Debe indicar la cantidad de tambores"></asp:RequiredFieldValidator>
							<asp:RangeValidator id="rv_txtCantid" runat="server" Font-Bold="True" Display="Dynamic" ControlToValidate="txtCantid"
								ErrorMessage="La cantidad de tambores supera la cantidad máxima permitida o no alcanza el mínimo necesario"
								Type="Integer" MaximumValue="10" MinimumValue="1"></asp:RangeValidator></TD>
					</TR>
					<TR>
						<TD style="BORDER-TOP: #1a326f 1px solid" align="right" colSpan="4">
							<asp:Button id="cmdAcepta" accessKey="a" tabIndex="12" runat="server" Text="Aceptar"></asp:Button>
							<asp:Button id="cmdCanCab" accessKey="c" tabIndex="13" runat="server" Text="Cancelar"></asp:Button></TD>
					</TR>
				</TABLE>
			</asp:panel><asp:panel id="pnlCuerpo" runat="server" Visible="False" HorizontalAlign="Right"><!--
				<TABLE class="DataTable" id="tblCuerpo" cellSpacing="0" cellPadding="0" width="100%" border="0"
					runat="server">
					<TR>
						<TD class="TDHeader" align="left" width="25%">Lote</TD>
						<TD class="TDHeader" align="left" width="75%" colSpan="2"></TD>
					</TR>
					<TR>
						<TD class="tdfondo1" align="center" width="25%">Tambor</TD>
						<TD class="tdfondo1" align="center" width="15%">Kilos</TD>
						<TD class="tdfondo1">Observaciones</TD>
					</TR>
				</TABLE>
				-->
				<asp:Table id="tblTambor" Runat="server" Width="100%" CssClass="DataTable" CellSpacing="0"
					CellPadding="0">
					<asp:TableRow>
						<asp:TableCell Width="25%" Height="18px" HorizontalAlign="Left" Text="Lote" CssClass="tdmenu"></asp:TableCell>
						<asp:TableCell ColumnSpan="2" Width="75%" HorizontalAlign="Left" CssClass="tdmenu"></asp:TableCell>
					</asp:TableRow>
					<asp:TableRow>
						<asp:TableCell Width="25%" HorizontalAlign="Center" Text="Tambor" CssClass="tdprincipal"></asp:TableCell>
						<asp:TableCell Width="15%" HorizontalAlign="Center" Text="Kilos" CssClass="tdprincipal"></asp:TableCell>
						<asp:TableCell Width="60%" HorizontalAlign="Center" Text="Observaciones" CssClass="tdprincipal"></asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Enabled="False" ID="txtKilo_1"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_1"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Enabled="False" ID="txtKilo_2"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_2"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Enabled="False" ID="txtKilo_3"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_3"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Enabled="False" ID="txtKilo_4"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_4"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Enabled="False" ID="txtKilo_5"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_5"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Enabled="False" ID="txtKilo_6"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_6"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Enabled="False" ID="txtKilo_7"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_7"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Height="100%" Enabled="False" ID="txtKilo_8"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="txtObse_8"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Height="100%" Enabled="False" ID="Textbox1"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="Textbox2"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
					<asp:TableRow Visible="False">
						<asp:TableCell CssClass="txtazul" VerticalAlign="Top" Text=" "></asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" BorderWidth="0" Width="100%" Height="100%" Enabled="False" ID="Textbox3"></asp:TextBox>
						</asp:TableCell>
						<asp:TableCell VerticalAlign="Top">
							<asp:TextBox runat="server" TextMode="MultiLine" Width="100%" ID="Textbox4"></asp:TextBox>
						</asp:TableCell>
					</asp:TableRow>
				</asp:Table>
				<asp:Button id="cmdGrabar" accessKey="a" tabIndex="14" runat="server" Text="Aceptar"></asp:Button>
				<asp:Button id="cmdCancel" accessKey="c" tabIndex="15" runat="server" Text="Cancelar"></asp:Button>
			</asp:panel><INPUT id="hdnImprim" type="hidden" value="0" runat="server"> <INPUT id="hdnPathRaiz" type="hidden" name="hdnPathRaiz" runat="server">
			<INPUT id="hdnTambores" type="hidden" name="hdnTambores" runat="server"> <INPUT id="hdnPrintInfo" type="hidden" name="hdnPrintInfo" runat="server">&nbsp;
			<div align="center"><asp:label id="lblMensaje" runat="server" Visible="False" Font-Size="Large" Font-Names="Tahoma">Imprimiendo.... Aguarde un momento</asp:label>
				<P></P>
			</div>
		</FORM>
	</body>
</HTML>
