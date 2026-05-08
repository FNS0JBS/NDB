<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Page language="c#" Codebehind="Message.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.Message" %>
<ndb8:tabmenu id="TabMenu" title="Job Status" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header" title="Job Status" runat="server"></ndb8:header>
<form id="MessageBox" method="post" runat="server">
	<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
		align="left" border="0">
		<tr>
			<td width="*">
				<asp:label id="lblGrid" runat="server"></asp:label>&nbsp;
			</td>
		</tr>
		<tr>
		</tr>
		<tr align="left" height="40">
			<td width="245">
				<asp:button id="ButtonOK" runat="server" cssclass="ndbButton" text="OK" OnClick="OK_Click"></asp:button>
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
