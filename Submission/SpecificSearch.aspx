<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="SpecificSearch.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Submission.SpecificSearch" %>
<ndb8:tabmenu id="TabMenu" title="Form Search" tabid="5" runat="server"></ndb8:tabmenu><ndb8:header id="Header" title="Form Search" runat="server"></ndb8:header>
<form id="frmSearch" method="post" runat="server">
	<table id="TableSearchCriteria" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<tr>
			<td width="159" height="22"><u>P</u>rogram</td>
			<td width="600"><asp:dropdownlist id="programList" accessKey="P" runat="server" width="580px" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="programList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20"></td>
			<td width="*"></td>
		</tr>
		<tr>
			<td width="159" height="22"><u>F</u>orm</td>
			<td width="600"><asp:dropdownlist id="formList" accessKey="F" runat="server" width="580px" cssclass="ndbTextBox" autopostback="True" onselectedindexchanged="formList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20"></td>
			<td width="*"></td>
		</tr>
		<tr>
			<td width="159" height="22"><u>S</u>tate</td>
			<td width="600"><asp:dropdownlist id="stateList" accessKey="S" runat="server" width="320px" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="stateList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20"></td>
			<td width="*"></td>
		</tr>
		<tr>
			<td width="159" height="22"><u>A</u>gency Code</td>
			<td width="600"><asp:dropdownlist id="agencyList" accessKey="A" runat="server" width="320px" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="agencyList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20"></td>
			<td></td>
		</tr>
		<tr>
			<td width="159" height="22">For Opera<u>t</u>ing Period</td>
			<td width="600"><asp:dropdownlist id="programYearList" accessKey="T" runat="server" width="80px" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="programYearList_SelectedIndexChanged"></asp:dropdownlist><asp:dropdownlist id="reportHalfYearList" runat="server" width="120px" cssclass="ndbTextBox" autopostback="false"></asp:dropdownlist><asp:dropdownlist id="reportQuarterList" runat="server" width="100px" cssclass="ndbTextBox" autopostback="false" onselectedindexchanged="reportQuarterList_SelectedIndexChanged"></asp:dropdownlist><asp:dropdownlist id="reportMonthList" runat="server" width="120px" cssclass="ndbTextBox" autopostback="false" onselectedindexchanged="reportMonthList_SelectedIndexChanged"></asp:dropdownlist>
                    </td>
			<td width="20"><asp:textbox id="txtPeriod" runat="server" Width="20px" Height="21px" visible="False"></asp:textbox></td>
			<td></td>
		</tr>
		<tr>
			<td width="159" height="7"></td>
			<td width="600" height="7"></td>
			<td width="20" height="7"></td>
			<td height="7"></td>
		</tr>
		<tr>
			<td colSpan="4"><asp:checkbox id="chkEstimate" accessKey="E" runat="server" text="Include <u>E</u>stimated Submissions"
					checked="False"></asp:checkbox></td>
		</tr>
		<tr>
			<td colSpan="4">
				<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
					align="left" border="0">
					<tr align="left" height="40">
						<td width="245"><asp:button id="ButtonSearch" runat="server" cssclass="ndbButton" text="Search" onclick="ButtonSearch_Click"></asp:button>&nbsp;<asp:button id="ButtonCancel" runat="server" cssclass="ndbButton" text="Cancel" Visible="False"></asp:button></td>
						<td width="*"><asp:label id="lblGrid" runat="server"></asp:label>&nbsp;</td>
					</tr>
					<tr height="20">
						<td colSpan="2">&nbsp;<asp:textbox id="txtSortField" runat="server" visible="False"></asp:textbox><asp:textbox id="txtSortOrder" runat="server" visible="False"></asp:textbox></td>
					</tr>
					<tr>
						<td colSpan="2"><asp:datagrid id="gridSearch" runat="server" gridlines="Horizontal" backcolor="White" borderwidth="1px"
								borderstyle="None" bordercolor="#E7E7FF" cellpadding="3" onitemdatabound="ItemDataBound" onitemcreated="ItemCreated"
								autogeneratecolumns="False" allowpaging="True" onpageindexchanged="PageIndexChange">
								<AlternatingItemStyle BackColor="#F7F7F7"></AlternatingItemStyle>
								<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
								<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
								<Columns>
									<asp:BoundColumn Visible="False" DataField="SubmissionId" HeaderText="Id"></asp:BoundColumn>
									<asp:BoundColumn DataField="ProgramId" SortExpression="ProgramId" HeaderText="Program">
										<ItemStyle Width="120px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="FormName" SortExpression="FormId" HeaderText="Form">
										<ItemStyle Width="100px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="Version" HeaderText="Version"></asp:BoundColumn>
									<asp:BoundColumn DataField="AgencyId" SortExpression="AgencyId" HeaderText="Agency">
										<ItemStyle Width="75px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="ForCYMonth" SortExpression="ForCYMonth" HeaderText="For">
										<ItemStyle Width="65px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="OnCYMonth" SortExpression="OnCYMonth" HeaderText="Sub/On">
										<ItemStyle Width="65px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="SubmissionTypeId" SortExpression="SubmissionTypeId" HeaderText="Type">
										<ItemStyle Width="60px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Revision" SortExpression="Revision" HeaderText="Rev."></asp:BoundColumn>
									<asp:BoundColumn DataField="StatusId" HeaderText="Status"></asp:BoundColumn>
									<asp:BoundColumn DataField="SignDate" HeaderText="SignDate" DataFormatString="{0:d}"></asp:BoundColumn>
									<asp:BoundColumn DataField="StampDate" HeaderText="StampDate" DataFormatString="{0:d}"></asp:BoundColumn>
									<asp:BoundColumn DataField="ProcessDate" HeaderText="UpdateDate" DataFormatString="{0:d}"></asp:BoundColumn>
									<asp:BoundColumn DataField="LastUpdateUserId" HeaderText="UpdateBy"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="FormId" HeaderText="FormId"></asp:BoundColumn>
									<asp:TemplateColumn>
										<ItemTemplate>
											<!--<asp:hyperlink runat="server" text="Xml" navigateurl='<%# "getsubmission.aspx?id=" + DataBinder.Eval(Container, "DataItem.SubmissionId", "{0}") + "&form=" + DataBinder.Eval(Container, "DataItem.FormId") + "&type=xml" %>' id="Hyperlink1" cssClass="gridLink">
											</asp:hyperlink>-->
										</ItemTemplate>
									</asp:TemplateColumn>
								</Columns>
								<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
							</asp:datagrid></td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
