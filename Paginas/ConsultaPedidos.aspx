<%@ Register TagPrefix="uc1" TagName="MainMenu" Src="MainMenu.ascx" %>
<%@ Page Language="vb" AutoEventWireup="false" Codebehind="ConsultaPedidos.aspx.vb" Inherits="PedidosMiel.ConsultaPedidos"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>ConsultaPedidos</title>
		<meta name="vs_showGrid" content="False">
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="VBScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
		<script language="vbscript" id="ConsultaPedidos" src="../Scripts/ConsultaPedidos.vbs"></script>
		<!--
		<script language="vbscript" id="SeleccionaCuenta" src="../Scripts/SeleccionaCuenta.vbs"></script>
		-->
	</HEAD>
	<BODY>
		<form id="Form1" method="post" runat="server">
			<TABLE class="DataTable" id="tblDatos" borderColor="#003366" cellSpacing="1" width="100%"
				border="0" runat="server" height="100%" cellPadding="0">
				<TR>
					<TD align="center" width="100%" colSpan="8">
						<uc1:MainMenu id="MainMenu1" runat="server"></uc1:MainMenu></TD>
				</TR>
				<TR>
				</TR>
				<TR>
					<TD width="100%" colSpan="8" height="10"></TD>
				</TR>
				<TR>
					<TD class="tdtitulo" width="100%" colSpan="8" style="BORDER-BOTTOM: #1a326f 1px solid">Consulta 
						de Pedidos</TD>
				</TR>
				<TR>
					<TD class="tdmenu" width="10%" colSpan="8">
						<table height="100%" cellSpacing="0" cellPadding="0" border="0" class="tdmenu">
							<tr>
								<td width="114" class="tdmenu" style="WIDTH: 114px">
									<asp:Literal id="litProVen" runat="server" Text="Productor"></asp:Literal>
									&nbsp;&nbsp;</td>
								<td colspan="4" class="tdmenu" style="WIDTH: 420px">
									<asp:textbox id="txtNomPro" tabIndex="1" runat="server" Columns="40" ToolTip="Nombre" ReadOnly="True"></asp:textbox>&nbsp;
									<asp:textbox id="txtCtaPro" runat="server" Columns="20" ToolTip="Cuenta" ReadOnly="True" Width="120px"></asp:textbox>
								</td>
								<td width="15%">
									<asp:hyperlink id="lnkProSel" runat="server" NavigateUrl="#" ToolTip="Selecciona un productor"
										tabIndex="2" Visible="False">Seleccionar</asp:hyperlink>
								</td>
								<td rowspan="2" vAlign="middle" align="center" style="WIDTH: 95px">
									<asp:button id="cmdBuscar" runat="server" Text="Buscar" accessKey="B" tabIndex="5"></asp:button>
								</td>
								<td rowspan="2" vAlign="middle" align="center" style="WIDTH: 75px">
									<asp:button id="cmdVolver" runat="server" Text="Volver" accessKey="V" tabIndex="6" Visible="False"></asp:button>
								</td>
							</tr>
							<tr>
								<td width="114" class="tdmenu" style="WIDTH: 114px">&nbsp;Fecha desde &nbsp;</td>
								<td class="tdmenu"><asp:textbox id="txtFecDesde" runat="server" Columns="15" tabIndex="3" Width="90px"></asp:textbox></td>
								<td class="tdmenu">&nbsp;hasta&nbsp;
									<asp:textbox id="txtFecHasta" tabIndex="4" runat="server" Columns="15" Width="90px"></asp:textbox>&nbsp;(dd/mm/aaaa)</td>
								<td class="tdmenu" width="130">&nbsp;</td>
							</tr>
						</table>
					</TD>
				</TR>
				<TR>
					<TD class="tdprincipal" width="4%">Lote</TD>
					<TD class="tdprincipal" width="35%" align="center">Productor</TD>
					<TD class="tdprincipal" width="35%" bgColor="activecaption" align="center">Vendedor</TD>
					<TD class="tdprincipal" width="6%" bgColor="activecaption">Fec.Pedido</TD>
					<TD class="tdprincipal" width="4%" bgColor="activecaption">Tamb.</TD>
					<TD class="tdprincipal" width="4%" bgColor="activecaption">Status</TD>
					<TD class="tdprincipal" width="3%" bgColor="activecaption">&nbsp;</TD>
					<TD class="tdprincipal" width="3%" bgColor="activecaption">&nbsp;</TD>
				</TR>
				<tr>
					<td height="100%" colspan="8" width="100%">
						<iframe id="ifmDatos" marginWidth="0" marginHeight="0" frameBorder="no" height="100%" width="100%"
							scrolling="yes" runat="server"></iframe>
					</td>
				</tr>
			</TABLE>
		</form>
	</BODY>
</HTML>
