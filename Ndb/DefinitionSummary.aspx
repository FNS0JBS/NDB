<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="DefinitionSummary.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.DataDefinitionSummary" %>
<ndb8:tabmenu id="TabMenu" title="Element Definition Summary" tabid="11" runat="server"></ndb8:tabmenu><ndb8:header id="Header" title="Element Definition Summary" runat="server"></ndb8:header>
<form id="frmSearch" method="post" runat="server">
	<ndb8:footer id="Footer" runat="server"></ndb8:footer>
	<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
		align="left" border="0">
		<tr height="40">
			<td><asp:textbox id="txtSortField" runat="server" visible="False"></asp:textbox><asp:textbox id="txtSortOrder" runat="server" visible="False"></asp:textbox></td>
		</tr>
		<tr>
			<td><asp:datagrid id="dgSummary" runat="server" BackColor="White" AllowPaging="True" onpageindexchanged="PageIndexChange" PageSize="20"
					CellPadding="3" AutoGenerateColumns="False" AllowSorting="True" GridLines="Horizontal" BorderWidth="1px"
					BorderStyle="Solid" BorderColor="#E7E7FF">
					<AlternatingItemStyle bordercolor="#E7E7FF" borderwidth="1px" borderstyle="solid" BackColor="#F7F7F7"></AlternatingItemStyle>
					<ItemStyle ForeColor="#4A3C8C" BackColor="White" bordercolor="#E7E7FF" borderwidth="1px" borderstyle="solid"></ItemStyle>
					<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
					<Columns>
						<asp:BoundColumn DataField="Program" SortExpression="Program" HeaderText="Program"></asp:BoundColumn>
						<asp:BoundColumn DataField="ToBeReviewed" SortExpression="ToBeReviewed" HeaderText="To Be Reviewed"></asp:BoundColumn>
						<asp:BoundColumn DataField="ToBeConfirmed" SortExpression="ToBeConfirmed" HeaderText="To Be Confirmed"></asp:BoundColumn>
						<asp:BoundColumn DataField="Completed" SortExpression="Completed" HeaderText="Completed"></asp:BoundColumn>
						<asp:BoundColumn DataField="Total" SortExpression="Total" HeaderText="Total"></asp:BoundColumn>
					</Columns>
					<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
				</asp:datagrid></td>
		</tr>
		<tr>
			<td><asp:label id="lblGrid" runat="server" Font-Size="Smaller">Label</asp:label></td>
		</tr>
	</table>
</form>
