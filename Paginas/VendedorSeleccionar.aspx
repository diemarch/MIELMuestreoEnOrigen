<%@ Register TagPrefix="uc1" TagName="MainMenu" Src="MainMenu.ascx" %>
<%@ Page Language="vb" AutoEventWireup="false" Codebehind="VendedorSeleccionar.aspx.vb" Inherits="PedidosMiel.VendedorSeleccionar"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>Selección de Vendedores</title>
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="VBScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
		<script id="clientEventHandlersVBS" language="vbscript">
<!--
function Elegir( VendCode, VendName )
	form1.hdnVendedCode.value = VendCode
	form1.hdnVendedName.value = VendName
	form1.submit
End Function
-->
		</script>
		<script language="javascript" id="efectosjava" src="..\Scripts\EfectosJava.js"></script>
	</HEAD>
	<body>
		<form id="Form1" method="post" runat="server">
			<table class="DataTable" id="tblDatos" cellSpacing="1" cellPadding="1" width="100%" border="0"
				runat="server">
				<TR>
					<TD align="center" colSpan="2">
						<uc1:MainMenu id="MainMenu1" runat="server"></uc1:MainMenu></TD>
				</TR>
				<TR>
					<TD colSpan="2" height="10"></TD>
				</TR>
				<TR>
					<TD class="tdtitulo" colSpan="2" style="BORDER-BOTTOM: #1a326f 1px solid">
						SELECCIONE EL VENDEDOR</TD>
				</TR>
				<TR>
					<TD class="tdprincipal" align="center">Cuenta</TD>
					<TD class="tdprincipal" align="center">Vendedor</TD>
				</TR>
			</table>
			<INPUT id="hdnVendedCode" type="hidden" runat="server"> <INPUT id="hdnVendedName" type="hidden" runat="server">&nbsp;&nbsp;
		</form>
	</body>
</HTML>
