<%msg=request("msg")%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=windows-1252">
<meta name="GENERATOR" content="Microsoft FrontPage 6.0">
<meta name="ProgId" content="FrontPage.Editor.Document">
<title>Consulta Puertos</title>
<link rel="stylesheet" type="text/css" href="rbscweb/estilo1.css">
</head>

<body leftmargin="0" topmargin="0">
<br><br>
	<div align="center">
		<center>
			<table border="0" cellpadding="0" cellspacing="0" width="400" style="border-collapse: collapse" bordercolor="#111111">
				<tr>
					<td class="tdborder">
						<div align="center">
							<table border="0" cellspacing="1" width="100%">
								<tr>
									<td valign="top"  align="center" class="tableheader">
										<b><font face="Verdana" size="3" >¡ ERROR !</font></b>
									</td>
								</tr>
								<tr>
									<td valign="center" align="center" height="100">
										<b><font face="Verdana" size="3"><%=msg%></font></b>
									</td>
								</tr>
								<%if request("xpass")=1 then%>
									<tr>
										<td align="center">
											<img border="0" src="images/password.gif"><br>
											<font size="2"><%''<A href="#" style="text-decoration: none" onClick="window.open('seguridad/Password.htm', 'newWnd', 'width=300,height=280,resizable=1')">%>
											<a style="text-decoration: none" target="_self" href="rbscweb/WorkFlow/no%20se%20usan/Password.asp?xpass=1">
											<font size="2">Cambiar Password</font></a>
										</td>
									</tr>
								<%end if%>
							</table>
						</td>
					</tr>
				</table>
			</center>
		</div>
	</div>
</body>
</html>