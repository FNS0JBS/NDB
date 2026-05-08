<%@ Page language="c#" Codebehind="ConfirmJob.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.ConfirmJob" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Gate Confirmation" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header" title="Gate Confirmation" runat="server"></ndb8:header>
<form id="MessageBox" method="post" runat="server">
	<table style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
		align="left" border="0">
		<tr>
			<td width="*">
				<asp:label id="lblGrid" runat="server"></asp:label>&nbsp;
			</td>
		</tr>
		<tr>
		</tr>
		<tr>
		 <td>
		  <table>
			<tr align="left" height="40">
				<td><asp:button id="ButtonOK" runat="server" cssclass="ndbButton" text="OK" OnClick="OK_Click"></asp:button></td>
				<td>&nbsp;&nbsp;&nbsp;&nbsp;</td>
				<td><asp:button id="ButtonNo" runat="server" cssclass="ndbButton" text="Cancel" OnClick="No_Click"></asp:button></td>
			</tr>
		  </table>
		  </td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
