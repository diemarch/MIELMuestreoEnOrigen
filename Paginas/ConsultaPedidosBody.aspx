<%@ Page Language="vb" AutoEventWireup="false" Codebehind="ConsultaPedidosBody.aspx.vb" Inherits="PedidosMiel.ConsultaPedidosBody"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>ConsultaPedidosBody</title>
		<meta content="Microsoft Visual Studio .NET 7.1" name="GENERATOR">
		<meta content="Visual Basic .NET 7.1" name="CODE_LANGUAGE">
		<meta content="JavaScript" name="vs_defaultClientScript">
		<meta content="http://schemas.microsoft.com/intellisense/ie5" name="vs_targetSchema">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
		<script language="vbscript" id="TamboresImprimir" src="../Scripts/TamboresImprimir.vbs"></script>
		<script language="vbscript" id="TamboresMostrar" src="../Scripts/TamboresMostrar.vbs"></script>
		<script language="vbscript" id="LoteBorrar" src="../Scripts/LoteBorrar.vbs"></script>
		<script language="javascript" id="efectosjava" src="../Scripts/EfectosJava.js"></script>
	</HEAD>
	<body MS_POSITIONING="GridLayout">
		<FORM id="Form1" method="post" runat="server">
			<TABLE class="DataTable" id="tblDatos" borderColor="#003366" cellSpacing="1" width="95%"
				border="0" runat="server">
			</TABLE>
			<input type="hidden" id="hdnUValueToDelet" runat="server">
		</FORM>
	</body>
</HTML>
