<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="NewSubmissionSearch.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Submission.NewSubmissionSearch" %>
<ndb8:tabmenu id="Tabmenu1" title="Wildcard Search" tabid="4" focusfield="frmSearch.txtProgram"
	runat="server" />
<ndb8:header id="Header1" title="Submission Wildcard Search" runat="server" />
<form id="frmSearch" method="post" runat="server">
	<table id="TableSearchCriteria" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px"
		cellspacing="0" cellpadding="0" align="left" width="100%" border="0">
		<tr>
			<td width="120"><u>P</u>rogram&nbsp;/&nbsp;<u>F</u>orm</td>
			<td width="125"><asp:textbox id="txtProgram" accesskey="P" runat="server" cssclass="ndbTextBox" width="68"></asp:textbox><img src="../images/1pix.gif" width="2"><asp:textbox id="txtForm" accesskey="F" runat="server" width="50px" cssclass="ndbTextBox"></asp:textbox></td>
			<td width="40">&nbsp;</td>
			<td width="*">&nbsp;</td>
		</tr>
		<tr>
			<td width="120"><u>A</u>gency Code</td>
			<td width="125"><asp:textbox id="txtAgency" accesskey="A" runat="server" width="120px" cssclass="ndbTextBox"></asp:textbox></td>
			<td width="40" align="left"><a title="Open Agency search table" href="."><img src="../images/icon_search.gif" border="0"></a></td>
			<td width="*">&nbsp;</td>
		</tr>
		<tr>
			<td><U>M</U>odify Date</td>
			<td width="125"><asp:dropdownlist id="compareFlag" accessKey="C" runat="server" cssclass="ndbTextBox" Width="121px"></asp:dropdownlist></td>
			<td colspan="2"><asp:textbox id="txtCYMonth" accesskey="M" runat="server" width="120px" cssclass="ndbTextBox"></asp:textbox>
				&nbsp;&nbsp;Date Format( yyyymm )</td>
		</tr>
		<tr>
			<td><u>S</u>ubmissionType</td>
			<td><asp:textbox id="txtSubmissionType" accesskey="S" runat="server" width="120px" cssclass="ndbTextBox"></asp:textbox></td>
			<td colspan="2">&nbsp;</td>
		</tr>
		<tr>
			<td colspan="4">
				<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellspacing="0" cellpadding="0" align="left"
					width="100%" border="0">
					<tr align="left" height="40">
						<td width="245"><asp:button id="ButtonSearch" runat="server" cssclass="ndbButton" text="Search"></asp:button>&nbsp;
							<asp:button id="ButtonCancel" runat="server" cssclass="ndbButton" text="Cancel"></asp:button></td>
						<td width="*"><asp:label id="lblGrid" runat="server"></asp:label>&nbsp;</td>
					</tr>
					<tr height="20">
						<td colspan="2">&nbsp;<asp:textbox id="txtSortField" runat="server" visible="False"></asp:textbox><asp:textbox id="txtSortOrder" runat="server" visible="False"></asp:textbox></td>
					</tr>
					<tr>
						<td colspan="2">
							<asp:datagrid id="gridSearch" runat="server" gridlines="Horizontal" backcolor="White" borderwidth="1px"
								borderstyle="None" bordercolor="#E7E7FF" cellpadding="3" onitemdatabound="ItemDataBound" onitemcreated="ItemCreated"
								autogeneratecolumns="False" enableviewstate="False" allowpaging="True" onpageindexchanged="PageIndexChange"
								allowsorting="True" onsortcommand="SortCommand">
								<alternatingitemstyle backcolor="#F7F7F7"></alternatingitemstyle>
								<itemstyle forecolor="#4A3C8C" backcolor="White"></itemstyle>
								<headerstyle font-bold="True" forecolor="#F7F7F7" backcolor="#336699"></headerstyle>
								<columns>
									<asp:boundcolumn visible="False" datafield="SubmissionId" headertext="Id"></asp:boundcolumn>
									<asp:boundcolumn datafield="ProgramId" sortexpression="ProgramId" headertext="Program">
										<itemstyle width="90px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="FormId" sortexpression="FormId" headertext="Form">
										<itemstyle width="50px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn visible="False" datafield="Version" headertext="Version"></asp:boundcolumn>
									<asp:boundcolumn datafield="AgencyId" sortexpression="AgencyId" headertext="Agency">
										<itemstyle width="75px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="ForCYMonth" sortexpression="ForCYMonth" headertext="For">
										<itemstyle width="65px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="OnCYMonth" sortexpression="OnCYMonth" headertext="On">
										<itemstyle width="65px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="SubmissionTypeId" sortexpression="SubmissionTypeId" headertext="Type">
										<itemstyle width="60px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="Revision" sortexpression="Revision" headertext="Rev."></asp:boundcolumn>
									<asp:boundcolumn datafield="StatusId" headertext="Status"></asp:boundcolumn>
									<asp:boundcolumn datafield="SignDate" headertext="SignDate" dataformatstring="{0:d}"></asp:boundcolumn>
									<asp:boundcolumn datafield="StampDate" headertext="StampDate" dataformatstring="{0:d}"></asp:boundcolumn>
									<asp:boundcolumn datafield="ProcessDate" headertext="ProcessDate" dataformatstring="{0:d}"></asp:boundcolumn>
									<asp:boundcolumn datafield="LastUpdateUserId" headertext="UpdateBy"></asp:boundcolumn>
									<asp:templatecolumn>
										<itemtemplate>
											<asp:hyperlink runat="server" text="Xml" navigateurl='<%# "getsubmission.aspx?id=" + DataBinder.Eval(Container, "DataItem.SubmissionId", "{0}") + "&form=" + DataBinder.Eval(Container, "DataItem.FormId") + "&type=xml" %>' id="Hyperlink2" cssClass="gridLink">
											</asp:hyperlink>
										</itemtemplate>
									</asp:templatecolumn>
								</columns>
								<pagerstyle forecolor="#4A3C8C" backcolor="#E7E7FF" mode="NumericPages"></pagerstyle>
							</asp:datagrid>
						</td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer1" runat="server" />
