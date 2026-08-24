<%@ Control Language="vb" AutoEventWireup="false" Codebehind="MainMenu.ascx.vb" Inherits="PedidosMiel.MainMenu" TargetSchema="http://schemas.microsoft.com/intellisense/ie5" %>
<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
<TABLE id="Table1" cellSpacing="0" cellPadding="0" width="100%" border="0">
	<TR>
		<TD class="TableHeader" align="left" style="WIDTH: 434px" height="19">&nbsp;LABORATORIO 
			MIEL - Pedidos de Análisis
		</TD>
		<TD class="TableHeader" align="right" height="19">
			<asp:literal id="litUser" runat="server"></asp:literal>
		&nbsp;| 
		</TD>
		<TD class="TableHeader" align="right" height="19" width="56">
			<p align="center">
			<a href="OnlyMenu.aspx">
			<img border="0" src="../imagenes/help.gif" width="11" height="13"></a>
			<span style="font-weight: 400"><font size="1">Ayuda</font></span></TD>
	</TR>
</TABLE>
<TABLE cellSpacing="0" cellPadding="0" width="100%" border="0">
	<TR>
		<TD id="tdCargaPedido" align="left" runat="server" class="tdmenu" height="19">&nbsp;
			<asp:Image id="Image1" runat="server" ImageUrl="../imagenes/cargapedido.gif"></asp:Image>
			<asp:hyperlink id="lnkCarPed" runat="server" NavigateUrl="PedidoABM.aspx">Carga de Pedidos</asp:hyperlink></TD>
		<TD id="tdConsultaPedido" align="left" runat="server" class="tdmenu" height="19">
			<asp:Image id="Image2" runat="server" ImageUrl="../imagenes/consultapedido.gif"></asp:Image>&nbsp;<asp:hyperlink id="lnkConPed" runat="server" NavigateUrl="ConsultaPedidos.aspx" ToolTip="Consulta, Modifica, Reimprime Pedidos">Consulta Pedidos</asp:hyperlink></TD>
		<TD class="tdmenu" id="tdConfirmaPedido" align="left" height="19" runat="server">
			<asp:Image id="Image3" runat="server" ImageUrl="../imagenes/confirmaped.gif"></asp:Image>&nbsp;<asp:hyperlink id="lnkConfir" runat="server" NavigateUrl="ConfirmaPedidos.aspx">Confirma Pedidos</asp:hyperlink></TD>
		<TD class="tdmenu" id="tdCambiaVendedor" align="left" height="19" runat="server">
			<asp:Image id="Image4" runat="server" ImageUrl="../imagenes/vendedor.gif"></asp:Image>&nbsp;<asp:hyperlink id="lnkSelVen" runat="server" NavigateUrl="VendedorSeleccionar.aspx">Selecciona Vendedor</asp:hyperlink></TD>
		<TD class="tdmenu" id="tdCambiaUsuario" align="left" height="19" runat="server">
			<asp:Image id="Image5" runat="server" ImageUrl="../imagenes/usuario.gif"></asp:Image>&nbsp;<asp:hyperlink id="lnkSelOpe" runat="server" NavigateUrl="VendedorInternoSeleccionar.aspx" ToolTip="Selecciona un operador de miel y su vendedor"> Selecciona Usuario</asp:hyperlink></TD>
	</TR>
</TABLE>