<%@ Page language="c#" Codebehind="Error_NoPermission.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Error_NoPermission" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>

<ndb8:tabmenu id="TabMenu" title="Error" runat="server" tabid="-1"></ndb8:tabmenu>
<ndb8:header id="Header" title="Error: Access Denied" runat="server"></ndb8:header>

<form id="frmSignIn" method="post" runat="server">
	<table id="TableError" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px" cellspacing="0" cellpadding="0" align="left" width="100%" border="0">
		<tr><td><div class="ndbError">You do not have permission to view the requested page.</div>
		</td></tr>
	</table>
</form>


<ndb8:footer id="Footer" runat="server"></ndb8:footer>
