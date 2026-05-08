<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="ListUser.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.ListUser" %>
<ndb8:tabmenu id="TabMenu" title="User List" focusfield="frmList.txtUserId" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header" title="User List" runat="server"></ndb8:header>
<form id="frmList" method="post" runat="server">
	<table id="TableList" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="1" width="100%" align="left" border="0">
		<tr>
			<td width="120">User <u>I</u>d&nbsp;/&nbsp;<u>N</u>ame</td>
			<td width="350"><asp:textbox id="txtUserId" autocomplete="off" accessKey="I" runat="server" width="80" cssclass="ndbTextBox"></asp:textbox><IMG src="../images/1pix.gif" width="2"><asp:textbox id="txtUserName" autocomplete="off" accessKey="N" runat="server" width="250" cssclass="ndbTextBox"></asp:textbox></td>
			<td width="40">&nbsp;</td>
			<td width="*">&nbsp;</td>
		</tr>
		<tr>
			<td width="120">User <u>G</u>roup</td>
			<td width="350" colSpan="2"><asp:dropdownlist id="listUserGroup" accessKey="G" runat="server" width="200" cssclass="ndbTextBox" onselectedindexchanged="listUserGroup_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="*"></td>
		</tr>
		<tr>
			<td width="120"><asp:label id="lblRegion" runat="server"><u>R</u>egion</asp:label></td>
			<td width="350" colSpan="2"><asp:dropdownlist id="listRegion" accessKey="R" runat="server" width="200" cssclass="ndbTextBox"></asp:dropdownlist></td>
			<td width="*"></td>
		</tr>
		<tr>
			<td colSpan="4" height="10"></td>
		</tr>
		<tr>
			<td colSpan="4">
				<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
					align="left" border="0">
					<tr align="left">
						<td width="318"><asp:button id="ButtonSearch" runat="server" cssclass="ndbButton" text="Search" onclick="ButtonSearch_Click"></asp:button>&nbsp;
							<asp:button id="ButtonClear" runat="server" cssclass="ndbButton" text="Clear" onclick="ButtonClear_Click"></asp:button>&nbsp;
							<asp:button id="ButtonAdd" runat="server" cssclass="ndbButton" text="Add New User" onclick="ButtonAdd_Click"></asp:button></td>
						<td width="15"></td>
						<td><asp:label id="lblMessage" runat="server" Width="304px"></asp:label></td>
					</tr>
					<tr>
						<td colSpan="3" height="10">&nbsp;</td>
					</tr>
					<tr>
						<td colSpan="3"><asp:datagrid id="gridUser" runat="server" PageSize="15" onpageindexchanged="PageIndexChange"
								allowpaging="True" autogeneratecolumns="False" onitemcreated="ItemCreated" onitemdatabound="ItemDataBound"
								cellpadding="3" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px" backcolor="White" gridlines="Horizontal">
								<AlternatingItemStyle BackColor="#F7F7F7" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></AlternatingItemStyle>
								<ItemStyle ForeColor="#4A3C8C" BackColor="White" bordercolor="#E7E7FF" borderstyle="Solid" borderwidth="1px"></ItemStyle>
								<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
								<Columns>
									<asp:BoundColumn Visible="False" DataField="UserId"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="Active"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="DaysSinceLastLogin"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="PasswordAge"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="AdminPasswordReset"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="AdminName"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="AdminAction"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="AdminTimestamp"></asp:BoundColumn>
									<asp:BoundColumn DataField="UserId" SortExpression="UserId" HeaderText="User Id">
										<ItemStyle Width="90px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Name" SortExpression="UserName" HeaderText="Name">
										<ItemStyle Width="200px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Email" SortExpression="Email" HeaderText="Email">
										<ItemStyle Width="210px"></ItemStyle>
									</asp:BoundColumn>
									<asp:TemplateColumn>
										<ItemTemplate>
&nbsp;&nbsp; 
<asp:LinkButton id="linkbuttonEdit" runat="server" Width="29px" CommandName="Edit" CssClass="gridLink">Edit</asp:LinkButton>
<asp:LinkButton id="linkbuttonDelete" runat="server" Width="45px" CommandName="Delete" CssClass="gridLink">Delete</asp:LinkButton>
<asp:LinkButton id="linkbuttonResetPassword" runat="server" CommandName="ResetPassword" CssClass="gridLink">Reset Password</asp:LinkButton>
<asp:label id="lblAdminAction" runat="server" ForeColor="Firebrick" Font-Italic="True"></asp:label>
</ItemTemplate>
									</asp:TemplateColumn>
								</Columns>
								<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
							</asp:datagrid></td>
					</tr>
					<tr>
						<td colSpan="3"><br>
							<asp:label id="lblNoUserFound" runat="server" Visible="False" Font-Bold="True" ForeColor="Navy">No user found that matches search criteria.</asp:label><INPUT id="hiddenMessage" type="hidden" runat="server">
						</td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
<script language="javascript">
function ConfirmDelete() {
	return confirm("Are you sure you want to delete this user?");
}
function ConfirmEnable() {
	return confirm("Are you sure you want to enable this user account?");
}
function ConfirmDisable() {
	return confirm("Are you sure you want to disable this user account?");
}

var vMessage = document.forms.frmList.hiddenMessage;
if (vMessage.value != ""){
   alert(vMessage.value);
}</script>
