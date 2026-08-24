<%@ Page Language="vb" AutoEventWireup="false" Codebehind="PedidoPrint3.aspx.vb" Inherits="PedidosMiel.PedidoPrint3"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>Impresion</title>
		<meta name="GENERATOR" content="Microsoft Visual Studio .NET 7.1">
		<meta name="CODE_LANGUAGE" content="Visual Basic .NET 7.1">
		<meta name="vs_defaultClientScript" content="JavaScript">
		<script language="vbscript" id="PageScript" src="../Scripts/PedidoPrint3.vbs"></script>
		<meta name="vs_targetSchema" content="http://schemas.microsoft.com/intellisense/ie5">
	</HEAD>
	<body MS_POSITIONING="GridLayout">
		<form id="Form1" method="post" runat="server">
			<INPUT id="hdnPrintInfo" type="hidden" runat="server" style="Z-INDEX: 101; LEFT: 8px; WIDTH: 296px; POSITION: absolute; TOP: 8px; HEIGHT: 22px"
				size="44"><INPUT id="hdnPathRaiz" style="Z-INDEX: 102; LEFT: 8px; WIDTH: 296px; POSITION: absolute; TOP: 48px; HEIGHT: 22px"
				type="hidden" runat="server" size="44">
			<asp:Label id="lblMensage" style="Z-INDEX: 103; LEFT: 16px; POSITION: absolute; TOP: 16px"
				runat="server" Font-Names="Tahoma" Font-Size="Large" Width="344px">Imprimiendo...</asp:Label>
		</form>
	</body>
</HTML>
