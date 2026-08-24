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
session("Interno")="N"
session("veMiel")="N"  ' Si es usuario 602
session("gcuenta")=""
session("OcultaCondicion")="N"

Dim valores
valore=""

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
  strsql = " SELECT D_NO,valores,FILTRO,valores_old "
  strsql = strsql & " FROM a_access "
  strsql = strsql & " WHERE (upper(TRIM(U_NO))= '" &Ucase(TRIM(session("gusuario")))& "') "
  strsql = strsql & " AND D_NO IN ('500', '601', '602', '603', '605', '900') "
  orecord.open strsql, oconect

'response.write strsql
'response.end

if orecord.eof then
	cerrarconexion()
	Response.Redirect "No_Usuario.htm"
else

  do while not orecord.eof
 	 Select Case oRecord("d_no")
 		'case  "500" 
   		'	session("interno")="Y"
		case  "601"
			valores=orecord("valores")
        Case "602"
            session("veMiel") = "Y"
        Case "603"
			valores=orecord("valores")
		Case "605"
			session("OcultaCondicion")="Y"
        Case "900" 
            session("supervisor") = "Y"
            session("filtrocuentas")=""
    End Select 
	
  	if valores <> "" then ' tiene cuentas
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
		
  oRecord.MoveNext
  Loop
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