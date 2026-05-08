<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="ListUserGroup.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.ListUserGroup" %>
<ndb8:tabmenu id="TabMenu" title="User Group List" tabid="11" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" title="User Group List" runat="server"></ndb8:header>
<form id="frmList" method="post" runat="server">
	<table id="TableList" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<tr>
			<td colspan="4">
				<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellspacing="0" cellpadding="0" align="left"
					width="100%" border="0">
					<tr align="left">
						<td valign="top" align="left" width="150">
							<asp:button id="ButtonAdd" runat="server" text="Add New Group" onclick="ButtonAdd_Click"></asp:button></td>
						<td><asp:label id="lblMessage" runat="server" Width="448px"></asp:label></td>
					</tr>
					<tr>
						<td colspan="2" height="10"></td>
					</tr>
					<tr>
						<td colspan="2">
							<asp:datagrid id="gridUserGroup" runat="server" gridlines="Horizontal" backcolor="White" borderwidth="1px"
								borderstyle="None" bordercolor="#E7E7FF" cellpadding="3" onitemdatabound="ItemDataBound" onitemcreated="ItemCreated"
								autogeneratecolumns="False" allowpaging="True" onpageindexchanged="PageIndexChange" PageSize="15">
								<AlternatingItemStyle BackColor="#F7F7F7"></AlternatingItemStyle>
								<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
								<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
								<Columns>
									<asp:BoundColumn DataField="UserGroupId" SortExpression="UserGroupId" HeaderText="UserGroupId">
										<ItemStyle Width="150px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Description" SortExpression="Description" HeaderText="Description">
										<ItemStyle Width="350px"></ItemStyle>
									</asp:BoundColumn>
									<asp:TemplateColumn>
										<ItemTemplate>
&nbsp;&nbsp; 
<asp:LinkButton id="linkbuttonEdit" runat="server" Width="29px" CommandName="Edit" CssClass="gridLink">Edit</asp:LinkButton>
<asp:LinkButton id="linkbuttonDelete" runat="server" CommandName="Delete" CssClass="gridLink">Delete</asp:LinkButton>
</ItemTemplate>
									</asp:TemplateColumn>
								</Columns>
								<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
							</asp:datagrid>
						</td>
					</tr>
					<tr>
						<td colspan="2"><INPUT type="hidden" id="hiddenMessage" runat="server"></td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
<script language="javascript">
function ConfirmDelete(){
	return confirm("Are you sure you want to delete this user group?");
}

var vMessage = document.forms.frmList.hiddenMessage;
if (vMessage.value != ""){
   alert(vMessage.value);
}</script>
