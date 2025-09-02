<!-- 网上订票 -->
<!--#include file="top.asp"-->

<form method="post" action="ordersave.asp">                     
           <table width="100%" height="480" border="0" cellpadding="0" cellspacing="3">
                                            <tr>
                                              <td width="23%" height="35" align="right">出发城市：</td>
                                              <td width="77%" height="35"><font>
                                                <input name="fromcity" type="text" class="inn" id="hx"  value="" size="20" maxlength="36">
                                              </font></td>
                                            </tr>
                                            <tr>
                                              <td height="35" align="right">目的城市：</td>
                                              <td height="35"><font>
                                                <input name="tocity" type="text" class="inn" id="hx2"  value="" size="20" maxlength="36">
                                              </font></td>
                                            </tr>
                                            <tr>
                                              <td height="35" align="right">订票数量：</td>
                                              <td width="77%" height="35"><font>
                                                <select name="ordernumber" class="inn" id="shu">
                                                  <option value="0" selected>请选择</option>
                                                  <option value="1">1</option>
                                                  <option value="2">2</option>
                                                  <option value="3">3</option>
                                                  <option value="4">4</option>
                                                  <option value="5">5</option>
                                                  <option value="6">6</option>
                                                  <option value="7">7</option>
                                                  <option value="8">8</option>
                                                </select>
                                              </font><font color="#FF0000">*</font></td>
                                            </tr>
                                            <tr>
                                              <td height="35" align="right">登机日期：</td>
                                              <td width="77%" height="35"><font>
                                                <input name="ondate" type="text" class="inn" id="rq"  value="" size="24" maxlength="36">
                                              </td>
                                            </tr>
                                            <tr>
                                              <td height="35" align="right">您的姓名：</td>
                                              <td width="77%" height="35"><font>
                                                <input name="name" type="text" class="inn" id="name"  size="18" maxlength="36">
                                                <select name="gender" class="inn" id="xb">
                                                  <option value="先生" selected>先生</option>
                                                  <option value="女士">女士</option>
                                                </select>
                                              </font><font color="#FF0000">*</font></td>
                                            </tr>
                                            <tr>
                                              <td height="35" align="right">电话号码：</td>
                                              <td width="77%" height="35"><font>
                                                <input name="phone" type="text" class="inn" id="phone"  size="18" maxlength="36">
                                              </font><font color="#FF0000">*</font></td>
                                            </tr>
                                            <tr>
                                              <td height="35" align="right">电子邮件：</td>
                                              <td height="35"><font>
                                                <input name="email" type="text" class="inn" id="email"  size="18" maxlength="36">
                                              </font></td>
                                            </tr>
                                            <tr>
                                              <td width="23%" height="35" align="right"> 送票地址： </td>
                                              <td width="77%" height="35"><input name="address" type="text" class="inn" id="dz" style="font-size: 14px" size="42" maxlength="36"><font color="#FF0000">*</font></td>
                                            </tr>
                                            <tr>
                                              <td width="23%" height="1" valign="top" align="right"> 备注： </td>
                                              <td width="77%" height="1" valign="top"><textarea rows="10" name="memo" cols="45" style="font-size: 14px" class="inn"></textarea>
                                              </td>
                                            </tr>
                                            <tr>
                                              <td width="23%" height="22" valign="top"></td>
                                              <td width="77%" height="22" valign="top"><input class="inna" type="submit" value="提交留言" name="cmdOk">
                                              </td>
                                            </tr>
                                          </table>
</form>
<!--#include file="bottom.asp"-->