<%@ Page Language="vb" AutoEventWireup="false" Codebehind="CuentasSeleccionarBody.aspx.vb" Inherits="PedidosMiel.CuentasSeleccionarBody" enableViewState="False"%>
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
		<script language="vbscript" id="clientEventHandlersVBS">
Sub Selecciona( Cuenta, Nombre )
	window.returnValue = Cuenta & "|" & Nombre
	window.close()
End Sub

Sub window_onload
	window.returnValue = ""
End Sub
		 </script>
		<script language="javascript" id="efectosjava" src="../Scripts/EfectosJava.js"></script>
	</HEAD>
	<body>
		<FORM id="Form1" method="post" runat="server">
			<TABLE class="DataTable" id="tblDatos" borderColor="#003366" cellSpacing="1" width="95%"
				border="0" runat="server">
			</TABLE>
		</FORM>
	</body>
</HTML>
