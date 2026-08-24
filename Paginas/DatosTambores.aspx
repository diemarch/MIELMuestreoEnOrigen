<%@ Page Language="vb" AutoEventWireup="false" Codebehind="DatosTambores.aspx.vb" Inherits="PedidosMiel.DatosTambores"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>Datos de los Tambores</title>
		<meta name="vs_showGrid" content="True">
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="JavaScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<script language="vbscript" id="PageScript" src="../Scripts/DatosTambores.vbs"></script>
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
	</HEAD>
	<body>
		<form id="Form1" method="post" runat="server">
			<TABLE id="tblTambores" cellSpacing="1" cellPadding="1" width="100%" border="0" runat="server">
				<TR>
					<TD class="TableHeader" width="70%" colSpan="3">Lote Nº:</TD>
				</TR>
				<TR>
					<TD class="tdprincipal" width="10%">Tambor</TD>
					<TD class="tdprincipal">Observacion</TD>
				</TR>
			</TABLE>
			<p align="center">
				<a href="#" id="lnkCerrar">Cerrar</a></p>
		</form>
	</body>
</HTML>
