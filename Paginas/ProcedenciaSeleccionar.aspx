<%@ Register TagPrefix="uc1" TagName="MainMenu" Src="MainMenu.ascx" %>
<%@ Page Language="vb" AutoEventWireup="false" Codebehind="ProcedenciaSeleccionar.aspx.vb" Inherits="PedidosMiel.ProcedenciaSeleccionar" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>Selección de Vendedores</title>
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="VBScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<base target="_self">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
		<script id="clientEventHandlersVBS" language="vbscript">
<!--
sub window_onload()
	window.returnValue = ""
end sub
-->
		</script>
		<script language="javascript" id="efectosjava" src="..\Scripts\EfectosJava.js"></script>
	</HEAD>
	<body>
		<form id="Form1" method="post" runat="server">
			<table class="DataTable" id="tblDatos" cellSpacing="1" cellPadding="1" width="100%" border="0"
				runat="server" height="95%">
				<TR>
					<TD class="tdtitulo" colSpan="2" style="BORDER-BOTTOM: #1a326f 1px solid">
						Seleccione la procedencia</TD>
				</TR>
				<TR>
					<TD style="BORDER-BOTTOM: #1a326f 1px solid" colSpan="2" class="tdmenu">&nbsp;Nombre
						<asp:TextBox id="txtPattern" runat="server" Width="272px"></asp:TextBox>&nbsp;
						<asp:Button id="cmdBuscar" runat="server" Text="Buscar"></asp:Button></TD>
				</TR>
				<TR>
					<TD class="tdprincipal" align="center" width="75%">Nombre</TD>
					<TD class="tdprincipal" align="center">Código</TD>
				</TR>
				<TR>
					<TD align="center" width="75%" height="90%" colSpan="2">
						<IFRAME id="ifmDatos" marginWidth="0" marginHeight="0" frameBorder="no" width="100%" scrolling="yes"
							height="95%" runat="server"></IFRAME>
					</TD>
				</TR>
			</table>
			&nbsp;
		</form>
	</body>
</HTML>
