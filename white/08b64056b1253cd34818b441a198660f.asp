<%

   set conn=server.createobject("adodb.connection")
   connstr="Driver=Microsoft Access Driver (*.mdb);dbq=" & Server.MapPath("#pwzx.mdb")
   conn.open connstr

%>