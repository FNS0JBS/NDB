<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="AutoGenDashBoard.aspx.cs" Inherits="Ndb8.Web.Admin.AutoGenDashBoard" aspcompat=true %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu" title="General Programs Dashboard Data" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header" title="General Programs Dashboard Data" runat="server"></ndb8:header>
<form id="MessageBox" method="post" runat="server">
	<table style="TABLE-LAYOUT: fixed" cellSpacing="2" cellPadding="2" width="100%" align="left" border="0">		
		<tr>
            <td >
						<asp:label id="lblCurrentData" runat="server"></asp:label></td>
        </tr>
        
        <tr height="20px"></tr>
        <tr>
			
						<td><asp:button id="ButtonOK" onclick="OK_Click" runat="server" cssclass="ndbButton" text="Get Report"></asp:button></td>								
		</table>
 </form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
