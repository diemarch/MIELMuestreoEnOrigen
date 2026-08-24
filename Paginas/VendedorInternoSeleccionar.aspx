<%@ Page Language="vb" AutoEventWireup="false" Codebehind="VendedorInternoSeleccionar.aspx.vb" Inherits="PedidosMiel.VendedorInternoSeleccionar"%>
<%@ Register TagPrefix="uc1" TagName="MainMenu" Src="MainMenu.ascx" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>Selección de Vendedores Internos</title>
		<meta name="GENERATOR" content="Microsoft Visual Studio .NET 7.1">
		<meta name="CODE_LANGUAGE" content="Visual Basic .NET 7.1">
		<meta name="vs_defaultClientScript" content="JavaScript">
		<meta name="vs_targetSchema" content="http://schemas.microsoft.com/intellisense/ie5">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
		<script language="javascript" id="efectosjava" src="../Scripts/EfectosJava.js"></script>
		<script id="clientEventHandlersVBS" language="vbscript">
<!--
function Elegir( Code, Name, VendCode, VendName, List, lEliPro )
	form1.hdnUserCode.value = Code
	form1.hdnUserName.value = Name
	form1.hdnUserList.value = List
	form1.hdnVendCode.value = VendCode
	form1.hdnVendName.value = VendName
	form1.hdnEligProd.value = lEliPro
	form1.submit
End Function
-->
		</script>
	</HEAD>
	<body>
		<form id="Form1" method="post" runat="server">
			<table class="DataTable" id="tblDatos" cellSpacing="1" cellPadding="1" width="100%" border="0"
				runat="server">
				<TR>
					<TD style="HEIGHT: 16px" align="center" colSpan="4">
						<uc1:MainMenu id="MainMenu1" runat="server"></uc1:MainMenu></TD>
				</TR>
				<TR>
					<TD colSpan="4" height="10"></TD>
				</TR>
				<TR>
					<TD class="tdtitulo" colSpan="4" style="BORDER-BOTTOM: #1a326f 1px solid">
						SELECCIONE EL Usuario Interno / Vendedor</TD>
				</TR>
				<TR>
					<TD class="tdprincipal" align="center" width="30%" colSpan="2">Cuenta</TD>
					<TD class="tdprincipal" align="center" width="70%">Vendedor</TD>
				</TR>
			</table>
			<INPUT id="hdnUserCode" type="hidden" runat="server" NAME="hdnUserCode"> <INPUT id="hdnUserName" type="hidden" runat="server" NAME="hdnUserName">
			<INPUT id="hdnVendCode" type="hidden" runat="server" NAME="hdnVendCode"> <INPUT id="hdnVendName" type="hidden" runat="server" NAME="hdnVendName">
			<INPUT id="hdnUserList" type="hidden" name="hdnUserList" runat="server"> <INPUT id="hdnEligProd" type="hidden" name="hdnEligProd" runat="server">
		</form>
	</body>
</HTML>
