<%
dim oConect
dim oRecord
dim cSQL
dim puerta

for each sessitem in session.contents
	session.contents(sessitem) = ""
next	

session("autent")= 0
session("FiltroCuentas") = ""
session("Supervisor") = "N"
'session("VePuerto") = "N"
'session("SupervisorPuerto") = "N"
session("gcuenta")=""

set oConect = server.createobject("ADODB.connection")
set oRecord = server.createobject("ADODB.recordset")

oConect.open Application("DSN2"), Application("user2"), Application("passw2")

cSQL = cSQL & "SELECT nrocoop, centro, zona, nombre " & _	
			  "FROM acaclave WHERE trim(upper(usuario))='" & _
			  Ucase(trim(Request("xUsuario"))) & "' AND trim(upper(password))='" & ucase(trim(request("xclave"))) & "'"

oRecord.open cSQL, oConect

If oRecord.eof then
	oRecord.close
	Set oRecord = Nothing
	oConect.close
	Set oConect = Nothing
    Response.Redirect "eerror.asp?msg=""El usuario o la password ingresados no existen"""
Else
  	session("gnombre")=orecord("NOMBRE") 'este se muestra en el encabezado y hay que dejarla solo para la carga variables
  	session("gnombreusuario")=orecord("NOMBRE") 'mostrar esta en el encabezado
  	session("gusuario")=Request("xUsuario")
	session("gpass")=request("xClave")
    oRecord.close
End If


 '******** se fija si tiene la puerta 601 para entrar al sitio o si es supervisor
  strsql = " SELECT D_NO,valores,FILTRO "
  strsql = strsql & " FROM a_access "
  strsql = strsql & " WHERE (upper(TRIM(U_NO))= '" &Ucase(TRIM(session("gusuario")))& "') "
  strsql = strsql & " AND D_NO IN ('601', '602', '603', '900') "
  orecord.open strsql, oconect

if orecord.eof then
	cerrarconexion()
	Response.Redirect "No_Usuario.htm"
else
  orecord.close
  
   	
  	'******** se fija si tiene numero de cuenta
  
  		strsql = " SELECT d_no,valores, valores_old, filtro "
  		strsql = strsql & " FROM a_access "
  		strsql = strsql & " WHERE (upper(TRIM(U_NO))= '" &trim(Ucase(session("gusuario")))& "') "
		strsql = strsql & " and (D_NO ='601' OR D_NO='603')"
  		orecord.open strsql, oconect
		
  		if not orecord.eof then
			Dim cArrayCuentas
  			cArrayCuentas = Split( orecord("valores") , "|")
			Dim cWhere
			session("gcuenta") = cArrayCuentas(0) 
			For i = 0 to Ubound(cArrayCuentas) 
				If i <> 0 Then 
					cWhere = cWhere & " ,"
				End If
				cWhere = cWhere & " '" & cArrayCuentas(i) & "'"
			Next
				session("FiltroCuentas") = "( "	& cWhere & " )"
		end if
end if
cerrarconexion()

sub cerrarconexion()
	orecord.close
	oconect.close
	set oconect = nothing
	set orecord = nothing
end sub	

response.redirect "descargas_buscar.asp"

%>