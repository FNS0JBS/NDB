<%@ Page language="c#" ASPCompat="true" Codebehind="OverDueSubmission.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Submission.OverDueSubmission" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<ndb8:tabmenu id="Tabmenu1" title="Overdue Submissions" runat="server" tabid="5"></ndb8:tabmenu><ndb8:header id="Header1" title="Overdue Submissions" runat="server"></ndb8:header>
<form id="frmSearch" method="post" runat="server">
	<TABLE id="TableSearchCriteria" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" align="left" border="0">
		<tr>
			<td>
				<table id="TableSearch" cellSpacing="0" cellPadding="0" align="left" border="0">
					<TR>
						<TD width="55">&nbsp; Form</TD>
						<TD width="350"><asp:dropdownlist id="FormList" runat="server" autopostback="True" cssclass="ndbTextBox" width="120px" onselectedindexchanged="FormList_SelectedIndexChanged"></asp:dropdownlist>&nbsp;&nbsp;
							<asp:label id="Label1" runat="server" Font-Size="Smaller" ForeColor="Navy">* For non-FSP only; use FPRS for FSP</asp:label></TD>
						<TD align="right"><asp:button id="btnExcelListing" runat="server" Width="112px" Text="Excel Listing" onclick="btnExcelListing_Click"></asp:button></TD>
					</TR>
					<TR>
						<TD width="55" height="20"></TD>
						<TD colSpan="2" height="18"><asp:label id="lblGrid" runat="server"></asp:label></TD>
					</TR>
					<tr height="20">
						<td colSpan="3"><asp:textbox id="txtSortField" runat="server" visible="False"></asp:textbox><asp:textbox id="txtSortOrder" runat="server" visible="False"></asp:textbox></td>
					</tr>
					<TR>
						<TD colSpan="3"><asp:datagrid id="dgMissing" runat="server" Width="800px" AllowPaging="True" onsortcommand="SortCommand"
								onpageindexchanged="PageIndexChange" PageSize="30" BackColor="White" CellPadding="3" AutoGenerateColumns="False"
								AllowSorting="True" GridLines="Horizontal" BorderWidth="1px" BorderStyle="None" BorderColor="#E7E7FF">
								<AlternatingItemStyle BorderColor="#E7E7FF" BackColor="#F7F7F7"></AlternatingItemStyle>
								<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
								<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
								<Columns>
									<asp:BoundColumn DataField="ProgramId" SortExpression="ProgramId" HeaderText="Program">
										<HeaderStyle Width="10px"></HeaderStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="FormId" SortExpression="FormId" HeaderText="Form">
										<HeaderStyle Width="10%"></HeaderStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="SubmissionTypeId" SortExpression="SubmissionTypeId" HeaderText="Type">
										<HeaderStyle Width="10%"></HeaderStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="ForCYMOnth" SortExpression="ForCYMonth" HeaderText="Rpt Month">
										<HeaderStyle Width="10%"></HeaderStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="AgencyIdName" SortExpression="AgencyIdName" HeaderText="Agency">
										<HeaderStyle Width="50%"></HeaderStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="DueDate" SortExpression="DueDate" HeaderText="Due Date">
										<HeaderStyle Width="10%"></HeaderStyle>
									</asp:BoundColumn>
								</Columns>
								<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
							</asp:datagrid></TD>
					</TR>
				</table>
			</td>
		</tr>
	</TABLE>
</form>
<ndb8:footer id="Footer1" runat="server"></ndb8:footer>
