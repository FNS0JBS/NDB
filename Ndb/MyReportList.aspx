<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="MyReportList.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.MyReportList" %>
<ndb8:tabmenu id="TabMenu" title="Saved Specs" runat="server"></ndb8:tabmenu><ndb8:header id="Header" runat="server"></ndb8:header>
<form id="frmList" method="post" runat="server">
	<TABLE id="TableList" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<TR>
			<TD width="64" height="24"></TD>
			<TD width="129" colSpan="2" height="24"><STRONG></STRONG></TD>
			<TD width="409" height="24"></TD>
		</TR>
		<tr>
			<td width="64" height="24"><u>R</u>eport</td>
			<td width="129" colSpan="2" height="24">
				<P><asp:dropdownlist id="reportList" accessKey="R" runat="server" autopostback="True" cssclass="ndbTextBox"
						width="200"></asp:dropdownlist></P>
				<P>&nbsp;</P>
			</td>
			<td width="409" height="24">
				<P>&nbsp;</P>
				<P>&nbsp;</P>
				<P>&nbsp;</P>
			</td>
		</tr>
		<!--		<tr>
			<td width=100 height=22><u>D</u>atabase</td>
			<td width=200 colSpan=2><asp:dropdownlist id="databaseList" accessKey="D" runat="server" width="200" cssclass="ndbTextBox" autopostback="False"></asp:dropdownlist></td>
			<td width=*></td>
		</tr>
-->
		<TR>
			<TD width="64" height="24">User ID</TD>
			
            <TD width="129" colSpan="2" height="24"><asp:textbox id="userIdTxt" runat="server" Width="200px" MaxLength="7" OnTextChanged="userIdTxt_TextChanged" autocomplete="off"></asp:textbox></TD>
           
            <!--
            <TD width="129" colSpan="2" height="24"><asp:textbox id="Textbox1" runat="server" Width="200px" ></asp:textbox></TD>
                 -->
			<TD width="409" height="24"><STRONG>Use "%" to denote wildcard to locate FNS user names</STRONG></TD>
		</TR>
		<TR>
			<TD width="64" height="24">DateTime</TD>
			<TD width="129" colSpan="2" height="25"><asp:textbox id="dateTimeTxt" runat="server" Width="200px"></asp:textbox></TD>
			<TD width="409" height="25"><STRONG>Acceptable Date Formats: yyyy, yyyymm, 
					yyyymm-yyyymm</STRONG></TD>
		</TR>
		<TR>
			<TD width="64" height="36"></TD>
			<TD width="64" height="36"><asp:button id="Button1" runat="server" Text="Filter" CausesValidation="True" onclick="Button1_Click"></asp:button></TD>
			<TD width="64" height="36"><asp:button id="Button2" runat="server" Text="Reset" CausesValidation="False" onclick="Button2_Click"></asp:button>
			<TD width="64" height="36"><asp:regularexpressionvalidator id="RegularExpressionValidator1" runat="server" Width="352px" Height="3px" ErrorMessage="RegularExpressionValidator"
					ControlToValidate="dateTimeTxt" ValidationExpression="(\d{6}-\d{6})|(\d{6})|(\d{4})"> Incorrect Date Format</asp:regularexpressionvalidator>
				<P></P>
			</TD>
		</TR>
		<tr>
			<td width="719" colSpan="4" height="16"><IMG height="10" src="../images/1pix.gif"></td>
		</tr>
		<tr>
			<td width="180" colSpan="2" height="30">
				<table cellSpacing="0" cellPadding="0" bgColor="#e7e7ff" border="0">
					<tr>
						<td><IMG height="20" alt="left curve" src="../images/left_curve.gif" width="10"></td>
						<td align="left">
							<div class="clsReportCriteriaHead" align="left"><%= NdbUser.Name %>
								's Specification</div>
						</td>
						<td align="right"><IMG height="20" alt="right curve" src="../images/right_curve.gif" width="10"></td>
					</tr>
				</table>
			</td>
			<td width="513" colSpan="2" height="30"></td>
		</tr>
		<tr>
			<td width="719" colSpan="4"><asp:datagrid id="gridMyReport" runat="server" Width="808px" onpageindexchanged="gridMyReport_PageIndexChange"
					allowpaging="True" autogeneratecolumns="False" onitemcreated="ItemCreated" onitemdatabound="ItemDataBound" cellpadding="3"
					bordercolor="#E7E7FF" borderstyle="None" borderwidth="1px" backcolor="White" gridlines="Horizontal" onselectedindexchanged="gridMyReport_SelectedIndexChanged">
					<AlternatingItemStyle BackColor="#F7F7F7"></AlternatingItemStyle>
					<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
					<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
					<Columns>
						<asp:BoundColumn Visible="False" DataField="UserReportId" HeaderText="Id"></asp:BoundColumn>
						<asp:BoundColumn DataField="ReportId" SortExpression="ReportId" HeaderText="ReportId">
							<ItemStyle Width="90px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="UserReportName" SortExpression="UserReportName" HeaderText="Name">
							<ItemStyle Width="150px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="Description" SortExpression="Description" HeaderText="Description">
							<ItemStyle Width="350px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="UserId" SortExpression="UserId" HeaderText="UserId">
							<ItemStyle Width="65px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="IsSharable" SortExpression="IsSharable" HeaderText="Share">
							<ItemStyle Width="30px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="UpdateDateTime" SortExpression="UpdateDateTime" HeaderText="Created On"
							DataFormatString="{0:d}">
							<ItemStyle Width="90px"></ItemStyle>
						</asp:BoundColumn>
						<asp:TemplateColumn>
							<ItemTemplate>
								<asp:HyperLink id=selectLink1 runat="server" width="50px" navigateurl='<%# "getReportCriteria.aspx?ur=" + DataBinder.Eval(Container, "DataItem.UserReportId", "{0}") + "&amp;r=" + DataBinder.Eval(Container, "DataItem.ReportId") + "&amp;db=" + databaseName %>' ForeColor="Blue">Select</asp:HyperLink>
							</ItemTemplate>
						</asp:TemplateColumn>
						<asp:TemplateColumn>
							<ItemTemplate>
								<asp:LinkButton id="deleteButton" runat="server" width="50px" CommandName="delete" ForeColor="Blue">Delete</asp:LinkButton>
							</ItemTemplate>
						</asp:TemplateColumn>
					</Columns>
					<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
				</asp:datagrid></td>
		</tr>
		<tr>
			<td width="719" colSpan="4"><IMG height="10" src="../images/1pix.gif"></td>
		</tr>
		<tr>
			<td width="180" colSpan="2">
				<table cellSpacing="0" cellPadding="0" bgColor="#e7e7ff" border="0">
					<tr>
						<td><IMG height="20" alt="left curve" src="../images/left_curve.gif" width="10"></td>
						<td align="left">
							<div class="clsReportCriteriaHead" align="left">Shared Specification</div>
						</td>
						<td align="right"><IMG height="20" alt="right curve" src="../images/right_curve.gif" width="10"></td>
					</tr>
				</table>
			</td>
			<td width="513" colSpan="2"></td>
		</tr>
		<tr>
			<td width="719" colSpan="4"><asp:datagrid id="gridShareReport" runat="server" Width="640px" onpageindexchanged="gridShareReport_PageIndexChange"
					allowpaging="True" autogeneratecolumns="False" onitemcreated="ItemCreated" onitemdatabound="ItemDataBound" cellpadding="3"
					bordercolor="#E7E7FF" borderstyle="None" borderwidth="1px" backcolor="White" gridlines="Horizontal">
					<AlternatingItemStyle BackColor="#F7F7F7"></AlternatingItemStyle>
					<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
					<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
					<Columns>
						<asp:BoundColumn Visible="False" DataField="UserReportId" HeaderText="Id"></asp:BoundColumn>
						<asp:BoundColumn DataField="ReportId" SortExpression="ReportId" HeaderText="ReportId">
							<ItemStyle Width="90px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="UserReportName" SortExpression="UserReportName" HeaderText="Name">
							<ItemStyle Width="150px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="Description" SortExpression="Description" HeaderText="Description">
							<ItemStyle Width="350px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="UserId" SortExpression="UserId" HeaderText="UserId">
							<ItemStyle Width="65px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="IsSharable" SortExpression="IsSharable" HeaderText="Share">
							<ItemStyle Width="30px"></ItemStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="UpdateDateTime" SortExpression="UpdateDateTime" HeaderText="Created On"
							DataFormatString="{0:d}">
							<ItemStyle Width="90px"></ItemStyle>
						</asp:BoundColumn>
						<asp:TemplateColumn>
							<ItemTemplate>
								<asp:HyperLink id=selectLink2 runat="server" navigateurl='<%# "getReportCriteria.aspx?ur=" + DataBinder.Eval(Container, "DataItem.UserReportId", "{0}") + "&amp;r=" + DataBinder.Eval(Container, "DataItem.ReportId") + "&amp;db=" + databaseName %>' ForeColor="Blue">Select</asp:HyperLink>
							</ItemTemplate>
						</asp:TemplateColumn>
					</Columns>
					<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
				</asp:datagrid></td>
		</tr>
	</TABLE>
</form>
<P><ndb8:footer id="Footer" runat="server"></ndb8:footer></P>
<P><STRONG>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
		<asp:label id="Label1" runat="server" Width="288px" ForeColor="Red"></asp:label>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</STRONG></P>
<P>&nbsp;</P>
<P>&nbsp;</P>
<P>&nbsp;</P>
<script language="javascript">
function ConfirmDelete() {
	return confirm("Are you sure you want to delete this report criteria?");
}

</script>
