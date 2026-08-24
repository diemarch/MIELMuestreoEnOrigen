<%@ Page Language="vb" AutoEventWireup="false" Codebehind="ErrorMostrar.aspx.vb" Inherits="PedidosMiel.ErrorMostrar" %>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>Información de Errores</title>
		<meta content="False" name="vs_showGrid">
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="JavaScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
	</HEAD>
	<body leftMargin="0" topMargin="10">
		<form id="Form1" method="post" runat="server">
			<TABLE id="tblDatos" borderColor="#003366" cellSpacing="1" width="100%" border="0" runat="server">
				<TR>
					<TD class="TableHeader" colSpan="2">Se produjo un error en la ejecución del sistema</TD>
				</TR>
				<TR>
					<TD class="tdBorder" width="25%"><b>Tipo de Error</b></TD>
					<TD class="tdfondo"></TD>
				</TR>
				<TR>
					<TD class="tdBorder" width="25%"><b>Título</b></TD>
					<TD class="tdfondo"></TD>
				</TR>
				<TR>
					<TD class="tdBorder" width="25%"><b>Mensaje</b></TD>
					<TD class="tdfondo"></TD>
				</TR>
				<TR>
					<TD vAlign="top" colSpan="2"></TD>
				</TR>
			</TABLE>
			&nbsp;
			<div align="center"><asp:panel id="pnlInfAdi" runat="server" Width="80%" Visible="False" HorizontalAlign="Center"
					BackImageUrl="../imagenes/Ftabla1.gif">
					<TABLE id="tblInfAdi" borderColor="#003366" cellSpacing="1" width="100%" border="0" runat="server">
						<TR>
							<TD class="tdfondo1" style="HEIGHT: 15px" vAlign="top">Información adicional</TD>
						</TR>
						<TR>
							<TD style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)" vAlign="top"></TD>
						</TR>
					</TABLE>
				</asp:panel></div>
		</form>
	</body>
</HTML>
