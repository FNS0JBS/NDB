<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="AggregateSearch.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Submission.AggregateSearch" %>
<ndb8:tabmenu id="TabMenu" title="Summary" runat="server" tabid="5"></ndb8:tabmenu><ndb8:header id="Header" title="Summary" runat="server"></ndb8:header>
<form id="frmSearch" method="post" runat="server">
	<TABLE id="TableSearchCriteria" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="780" align="left" border="0">
		<tr>
			<td width="153" height="22"><u>P</u>rogram</td>
			<td width="615"><asp:dropdownlist id="programList" accessKey="P" runat="server" width="528px" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="programList_SelectedIndexChanged"></asp:dropdownlist><asp:dropdownlist id="programGroupTypeList" accessKey="P" runat="server" cssclass="ndbTextBox" autopostback="True"
					visible="false"></asp:dropdownlist></td>
			<td width="20"></td>
			<td width="107"></td>
		</tr>
		<tr>
			<td width="153" height="22"><u>F</u>orm</td>
			<td width="615"><asp:dropdownlist id="formList" accessKey="F" runat="server" width="528px" cssclass="ndbTextBox" autopostback="True" onselectedindexchanged="formList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20"></td>
			<td width="107"></td>
		</tr>
		<tr>
			<td width="153" height="21"><u>L</u>ocation</td>
			<td colSpan="3" height="21" width="722"><asp:dropdownlist id="locationTypeList" accessKey="L" runat="server" width="120" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="locationTypeList_SelectedIndexChanged"></asp:dropdownlist><asp:dropdownlist id="locationRegionList" accessKey="R" runat="server" width="200" cssclass="ndbTextBox"
					autopostback="false"></asp:dropdownlist><asp:dropdownlist id="locationStateList" accessKey="S" runat="server" width="200" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="locationStateList_SelectedIndexChanged"></asp:dropdownlist>
				<asp:dropdownlist id="locationAgencyList" accessKey="A" runat="server" width="300" cssclass="ndbTextBox"
					autopostback="True"></asp:dropdownlist>
				<asp:RequiredFieldValidator id="valRequired" runat="server" ControlToValidate="locationAgencyList" ErrorMessage=""
					Display="dynamic">Agency code is requred. 
				</asp:RequiredFieldValidator>
			</td>
		</tr>
		<tr>
			<td width="153" height="22">For Opera<u>t</u>ing Period</td>
			<td colSpan="3" width="722"><asp:dropdownlist id="timeTypeList" accessKey="T" runat="server" width="120" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="timeTypeList_SelectedIndexChanged"></asp:dropdownlist><asp:dropdownlist id="timeYearList" runat="server" width="100" cssclass="ndbTextBox" autopostback="true" onselectedindexchanged="timeYearList_SelectedIndexChanged"></asp:dropdownlist><asp:dropdownlist id="timeQuarterList" runat="server" width="100" cssclass="ndbTextBox" autopostback="false"></asp:dropdownlist><asp:dropdownlist id="timeMonthList" runat="server" width="150" cssclass="ndbTextBox" autopostback="false"></asp:dropdownlist></td>
		</tr>
		<tr align="left" height="40">
			<td colSpan="3"><asp:button id="ButtonGetReport" runat="server" cssclass="ndbButton" text="Get Report" onclick="ButtonGetReport_Click"></asp:button>&nbsp;
				<asp:button id="ButtonXml" runat="server" cssclass="ndbButton" text="Get Xml" onclick="ButtonXml_Click"></asp:button>&nbsp;
				<asp:button id="ButtonCancel" runat="server" cssclass="ndbButton" text="Cancel" Visible="False"></asp:button></td>
			<td width="107"><asp:label id="lblGrid" runat="server"></asp:label>&nbsp;</td>
		</tr>
	</TABLE>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
