<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="Ndb8.Web.Admin.GetBFDLA.aspx.cs" Inherits="Ndb8.Web.Admin.GetBFDLA" aspcompat=true %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu1" title="General BFDLA Report" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header1" title="Generate BFDLA Report" runat="server"></ndb8:header>
<form id="MessageBox" method="post" runat="server">
	<table style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">		
		<tr height="20px"></tr>
        <tr>
			
						<td><asp:button id="ButtonOK" onclick="OK_Click" runat="server" cssclass="ndbButton" text="Get Report"></asp:button></td>								
		</table>
 </form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
