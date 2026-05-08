<%@ Page language="c#" Codebehind="ReportList.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.ReportList" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>

<ndb8:tabmenu id="TabMenu" title="Report List" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" runat="server"></ndb8:header>

<form id="frmNdb" method="post" runat="server">
	<table id="TableSignIn" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px" cellspacing="0" cellpadding="0" align="left" width="100%" height="80%" border="0">
		<tr valign="top"><td width="290px">
			<%= reportLink %>
		</td>
		<td width="*">
<iframe id="frameSample" width="100%" height="100%" frameborder="0" scrolling="auto"></iframe>
		</td>
		</tr>
	</table>
</form>

<ndb8:footer id="Footer" runat="server"></ndb8:footer>
