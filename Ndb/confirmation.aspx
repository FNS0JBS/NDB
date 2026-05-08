<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="confirmation.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.confirmation" %>
<ndb8:tabmenu id="TabMenu" title="Save Report Specification" focusfield="frmReport.txtSpecName"
	runat="server" />
<ndb8:header id="Header" title="Save Report Specification" runat="server" />
<form id="frmSignIn" method="post" runat="server">
	<table id="TableSignIn" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px"
		cellspacing="0" cellpadding="0" align="left" width="100%" border="0">
		<tr>
			<td>
				<asp:label id="lblMsg" runat="server"></asp:label>
			</td>
		</tr>
		<TR>
			<TD></TD>
		</TR>
		<tr>
			<td><asp:button id="ButtonFinish" runat="server" cssclass="ndbButton" text="Finished" onclick="ButtonFinish_Click"></asp:button></td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
