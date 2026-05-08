<%@ Page language="c#" ASPCompat="true" Codebehind="FilterOutputReport.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.FilterOutputReport" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Canned Report - All Locations" tabid="6" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" title="Canned Report - All Locations" runat="server"></ndb8:header>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
<form id="frmList" method="post" runat="server">
	<table>
		<tr>
			<td>
				<table id="TableMsg" cellspacing="0" cellpadding="0" align="left" border="0">
					<tr>
						<td><asp:Label id="lblExplanation" runat="server" Font-Bold="True" ForeColor="Navy">
							The ALL Locations canned report you are requesting requires long processing time.<br>
							You may submit this request to an NDB Contact Person for processing.
							</asp:Label>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td height="20"></td>
		</tr>
		<tr>
			<td>
				<table id="TableList" cellspacing="0" cellpadding="0" align="left" border="0">
					<tr>
						<td align="left" height="20">
							<asp:Label id="lblReport1" runat="server">Report:</asp:Label>
						</td>
						<td width="8">&nbsp;</td>
						<td>
							<asp:Label id="lblReport2" runat="server"></asp:Label>
						</td>
					</tr>
					<tr>
						<td align="left" height="20">
							<asp:Label id="lblLocation1" runat="server">Location:</asp:Label>
						</td>
						<td width="8">&nbsp;</td>
						<td>
							<asp:Label id="lblLocation2" runat="server">ALL</asp:Label>
						</td>
					</tr>
					<tr>
						<td align="left" height="20">
							<asp:Label id="lblTime1" runat="server">Time:</asp:Label>
						</td>
						<td width="8">&nbsp;</td>
						<td>
							<asp:Label id="lblTime2" runat="server"></asp:Label>
						</td>
					</tr>
					<tr>
						<td align="left" height="20">
							<asp:Label id="lblProject1" runat="server">Project:</asp:Label>
						</td>
						<td width="8">&nbsp;</td>
						<td>
							<asp:Label id="lblProject2" runat="server"></asp:Label>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td height="20"></td>
		</tr>
		<tr>
			<td>
				<asp:Button id="ButtonRequest" runat="server" Text="Request Canned Report" Width="180px" class="ndbButton" onclick="ButtonRequest_Click"></asp:Button>
				&nbsp;&nbsp;&nbsp;
				<asp:Button id="ButtonCancel" runat="server" Text="Cancel" class="ndbButton" onclick="ButtonCancel_Click"></asp:Button>
			</td>
		</tr>
		<tr>
			<td height="5"></td>
		</tr>
		<tr>
			<td>
				<asp:label id="lblMessage" runat="server" Width="504px" Height="48px"></asp:label>
			</td>
		</tr>
	</table>
</form>
