<%@ Page Language="vb" AutoEventWireup="false" Codebehind="CuentasSeleccionar.aspx.vb" Inherits="PedidosMiel.CuentasSeleccionar" EnableSessionState="True" smartNavigation="False" debug="False" enableViewState="True" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<TITLE>Selección de Cuentas</TITLE>
		<META http-equiv="Content-Type" content="text/html; charset=windows-1252">
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="VBScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<base target="_self">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
	</HEAD>
	<body>
		<FORM id="Form1" method="post" runat="server">
			<TABLE class="DataTable" id="tblDatos" borderColor="#003366" cellSpacing="1" width="100%"
				border="0" runat="server">
				<TR>
					<TD width="70%" colSpan="3" height="10"></TD>
				</TR>
				<TR>
					<TD class="tdtitulo" width="70%" colSpan="3" style="BORDER-BOTTOM: #1a326f 1px solid">Selección 
						de Cuentas</TD>
				</TR>
				<TR>
					<TD class="tdmenu" width="15%" colSpan="3">Nombre
						<asp:textbox id="txtNombre" runat="server" Width="328px"></asp:textbox><asp:button id="cmdBuscar" runat="server" Text="Buscar"></asp:button></TD>
				</TR>
				<TR>
					<TD class="tdprincipal" width="75%">Nombre</TD>
					<TD class="tdprincipal" align="center" width="22%" colSpan="1">Cuenta</TD>
					<td class="tdprincipal" width="3%">&nbsp;</td>
				</TR>
			</TABLE>
			<iframe id="ifmDatos" marginWidth="0" marginHeight="0" frameBorder="no" width="97%" scrolling="yes"
				height="85%" runat="server"></iframe>
		</FORM>
	</body>
</HTML>
