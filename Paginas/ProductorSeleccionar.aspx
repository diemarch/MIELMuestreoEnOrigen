<%@ Page Language="vb" AutoEventWireup="false" Codebehind="ProductorSeleccionar.aspx.vb" Inherits="PedidosMiel.ProductorSeleccionar"%>
<!DOCTYPE HTML PUBLIC "-//W3C//DTD HTML 4.0 Transitional//EN">
<HTML>
	<HEAD>
		<title>Selección de Productores</title>
		<meta name="GENERATOR" content="Microsoft Visual Studio .NET 7.1">
		<meta name="CODE_LANGUAGE" content="Visual Basic .NET 7.1">
		<meta name="vs_defaultClientScript" content="JavaScript">
		<meta name="vs_targetSchema" content="http://schemas.microsoft.com/intellisense/ie5">
		<LINK href="../estilo1.css" type="text/css" rel="stylesheet">
		<script language="vbscript" id="pagescript" src='../Scripts/ProductorSeleccionar.vbs"'>
		</script>
		<script language="vbscript">
Sub window_onload
	if form1.hdnExiste.value = "1" then
		window.returnValue = form1.hdnCuenta.value & "|" & form1.hdnNombre.value & "|" & form1.hdnExiste.value & "|0"
		window.close()
	end if
End Sub	
sub confirma( Cuenta, usaDefault )
	window.returnValue = cuenta & "|name|0|" & usaDefault
	window.close()
end sub
		</script>
	</HEAD>
	<body>
		<form id="Form1" method="post" runat="server">
			<TABLE id="Table1" cellSpacing="0" cellPadding="0" width="100%" border="0">
				<TR>
					<TD align="center" class="txtazul" style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)">
						No existe ningún productor con el número de CUIT indicado.&nbsp;
					</TD>
				</TR>
				<TR>
					<TD align="center" class="txtazul" style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)">
						Utilizar el productor por defecto?
					</TD>
				</TR>
				<tr>
					<td align="center" class="txtazul" style="BACKGROUND-IMAGE: url(../imagenes/Ftabla1.gif)">
						<a href="#" id="lnkSiDefault" runat="server">Si</a>&nbsp; - <a href="#" id="lnkNoDefault" runat="server">
							No</a>
					</td>
				</tr>
			</TABLE>
			<input type="hidden" id="hdnCuenta" name="hdnCuenta" runat="server"> <input type="hidden" id="hdnNombre" name="hdnNombre" runat="server">
			<input type="hidden" id="hdnExiste" name="hdnExiste" value="0" runat="server">
		</form>
	</body>
</HTML>
