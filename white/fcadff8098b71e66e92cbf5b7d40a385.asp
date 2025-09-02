<%@  language="VBScript" codepage="65001" %>
<% 
    dim cas_server 
    'cas server 地址
    cas_server = "http://xxx.com.cn/sso/" 

    ' 调用cas client api，进行单点登录，及server端校验请求
    function doCasLogin() 
        dim uid,ticket,url,backUrl 

        uid  = Session.Contents("Netid") 

        if uid="" then 

            ticket = Request.QueryString.Item("ticket").Item 

            if ticket="" then 

                backUrl = CasUtilGetPageUrl() 
                url = cas_server+"login?"+"service="+ backUrl 

                Response.Redirect(url) 
                Response.End 

            else 

                if InStr(Request.QueryString,"&ticket")=0 then 
                    backUrl = CasGetValidateBackUrl() 
                else 
                    backUrl = Split(backUrl,"&ticket")(0) 
                end if 

                set http = Server.CreateObject("MSXML2.ServerXMLHTTP") 

				call http.setOption(2,13056)
                url  =cas_server+"validate?ticket="+ticket+"&"+"service="+ backUrl 

                http.open "GET",url,false 
                http.send() 

                Response.write("text = " + http.responseText) 

                if InStr(Request.QueryString,"no")=0 then   '// Logon successful                     
                    Session.Contents("Netid") = Trim(Split(http.responseText,"yes")(1))
					Netid = Session.Contents("Netid")
					url = "getUser.asp?Netid="&Netid '本应用系统URL
                    Response.Redirect(url)
                end if 
            end if 
        end if 
    end function 

    ' Utils 

    function CasUtilGetPageUrl() 

        dim pageUrl 

        If Request.ServerVariables("https") = "on" Then 
            pageUrl = "https" 
        Else 
            pageUrl = "http" 
        End If 

        ' TODO : Support https protocol !! 
        pageUrl = pageUrl & "://" & Request.ServerVariables("server_name") 

        If Request.ServerVariables("server_port") <> 80 Then 
            pageUrl = pageUrl & ":" & Request.ServerVariables("server_port") 
        End if 

        pageUrl = pageUrl & Request.ServerVariables("path_info") 

        If Request.QueryString <> "" Then 
            pageUrl = pageUrl & "?" & server.URLEncode( Request.QueryString ) 
        End if 
        ' We have the current page URL. 
        CasUtilGetPageUrl = pageUrl 

    end function 

    function CasGetValidateBackUrl() 

        dim pageUrl 

        If Request.ServerVariables("https") = "on" Then 
            pageUrl = "https" 
        Else 
            pageUrl = "http" 
        End If 

        ' TODO : Support https protocol !! 
        pageUrl = pageUrl & "://" & Request.ServerVariables("server_name") 

        If Request.ServerVariables("server_port") <> 80 Then 
            pageUrl = pageUrl & ":" & Request.ServerVariables("server_port") 
        End if 

        pageUrl = pageUrl & Request.ServerVariables("path_info") 

        CasGetValidateBackUrl = pageUrl 

    end function 


    doCasLogin() 
%> 
