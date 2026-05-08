<%@ Page language="c#" Codebehind="MenuList.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.MenuList" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>

<ndb8:tabmenu id="TabMenu" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" runat="server"></ndb8:header>

<form id="frmMenuLink" method="post" runat="server">
	<table id="TableMenuLink" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px" cellspacing="0" cellpadding="0" align="left" width="100%" border="0">
		<tr><td>
			<%= menuLink %>
		</td></tr>
	</table>
</form>


<ndb8:footer id="Footer" runat="server"></ndb8:footer>
