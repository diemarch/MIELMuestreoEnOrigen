<%@ Register TagPrefix="uc1" TagName="MainMenu" Src="MainMenu.ascx" %>
<%@ Page Language="vb" AutoEventWireup="false" Codebehind="ConfirmaPedidos.aspx.vb" Inherits="PedidosMiel.ConfirmaPedidos"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>ConfirmaPedidos</title>
		<meta content="False" name="vs_showGrid">
		<meta content="Microsoft FrontPage 6.0" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="VBScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<script language="vbscript" id="PageScript" src="../Scripts/ConfirmaPedidos.vbs"></script>
		</SCRIPT>
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
	</HEAD>
	<body>
		<form id="Form1" method="post" runat="server">
			<TABLE class="DataTable" id="tblDatos" borderColor="#003366" height="100%" cellSpacing="0"
				width="100%" border="0" runat="server">
				<TR>
					<TD align="center" width="100%" colSpan="8">
						<uc1:MainMenu id="MainMenu1" runat="server"></uc1:MainMenu></TD>
				</TR>
				<TR>
					<TD width="100%" colSpan="8" height="10"></TD>
				</TR>
				<TR>
					<TD class="tdtitulo" width="100%" colSpan="8" style="BORDER-BOTTOM: #1a326f 1px solid">Confirmación 
						de Pedidos</TD>
				</TR>
				<TR>
					<td width="100%" colSpan="8" class="tdmenu">
						<table height="100%" cellSpacing="0" cellPadding="0" border="0">
							<tr>
								<TD style="WIDTH: 38px" class="tdmenu">
									&nbsp;Estado&nbsp;
								</TD>
								<TD class="tdmenu"><asp:dropdownlist id="ddEstado" runat="server">
										<asp:ListItem Value="1">Confirmados</asp:ListItem>
										<asp:ListItem Value="0" Selected="True">Sin Confirmar</asp:ListItem>
									</asp:dropdownlist>
									&nbsp;
								</TD>
								<TD class="tdmenu">
									&nbsp;Fecha desde&nbsp;
								</TD>
								<TD class="tdmenu"><asp:textbox id="txtDesFec" runat="server" MaxLength="12"></asp:textbox></TD>
								<TD class="tdmenu">
									&nbsp;Hasta&nbsp;
								</TD>
								<TD class="tdmenu"><asp:textbox id="txtHasFec" runat="server" MaxLength="12"></asp:textbox></TD>
								<TD align="center" vAlign="middle" class="tdmenu">&nbsp;
									<asp:button id="cmdBuscar" runat="server" Text="Buscar"></asp:button>
								</TD>
								<td align="center" class="tdmenu">&nbsp;
									<asp:button id="cmdVolver" runat="server" Text="Volver" Visible="False"></asp:button>
								</td>
							</tr>
						</table>
					</td>
				</TR>
				<TR>
					<TD width="100%" colSpan="8" height="10"></TD>
				</TR>
				<TR>
					<TD width="100%" colSpan="8">
						<P align="left"><asp:hyperlink id="lnkSAllSi" NavigateUrl="#" Runat="server">Selecciona todos |
							</asp:hyperlink><asp:hyperlink id="lnkSAllNo" NavigateUrl="#" Runat="server">Quita selección |</asp:hyperlink>
							<asp:LinkButton ID="lnkAcepta" Runat="server">Confirmar</asp:LinkButton></P>
					</TD>
				</TR>
				<TR>
					<TD class="tdprincipal" width="7%">&nbsp;Lote</TD>
					<TD class="tdprincipal" width="35%" align="center">&nbsp;Productor</TD>
					<TD class="tdprincipal" width="35%" align="center">&nbsp;Vendedor</TD>
					<TD class="tdprincipal" width="6%">Fec.Pedido</TD>
					<TD class="tdprincipal" width="4%">Tamb.</TD>
					<TD class="tdfondo" width="3%">&nbsp;</TD>
				</TR>
				<tr>
					<td colspan="8" width="100%" height="100%">
						<iframe id="ifmDatos" marginWidth="0" marginHeight="0" frameBorder="no" width="100%" scrolling="yes"
							height="100%" runat="server"></iframe>
					</td>
				</tr>
			</TABLE>
			<INPUT type="hidden" runat="server" name="hdnClaves" id="hdnClaves">
		</form>
	</body>
</HTML>
