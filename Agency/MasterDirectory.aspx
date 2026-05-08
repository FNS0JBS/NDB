<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Page language="c#" aspcompat="true" Codebehind="MasterDirectory.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Agency.MasterDirectory" %>
<ndb8:tabmenu id="TabMenu" title="Master Directory" tabid="5" runat="server"></ndb8:tabmenu><ndb8:header id="Header" title="Master Directory" runat="server"></ndb8:header>
<form id="MasterDirectory" method="post" runat="server">
	<TABLE style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px" cellSpacing="0"
		cellPadding="0" width="100%" align="left" border="0">
		<tr>
			<TD width="100"><asp:radiobutton id="RadioSNP" runat="server" OnCheckedChanged="OnCheckedChanged" AutoPostBack="True"
					GroupName="RdGroup" Text="SNP"></asp:radiobutton></TD>
			<TD width="231"></TD>
			<TD width="12"></TD>
			<TD width="100"><asp:radiobutton id="RadioFSP" runat="server" OnCheckedChanged="OnCheckedChanged" AutoPostBack="True"
					GroupName="RdGroup" Text="SNAP"></asp:radiobutton></TD>
			<td width="107"></td>
		</tr>
		<tr>
			<TD width="100"><asp:label id="lblAgencyType" runat="server"><u>A</u>gency Type:</asp:label></TD>
			<TD width="231"><asp:dropdownlist id="programTypeList" accessKey="A" runat="server" align="left" cssclass="ndbTextBox"
					width="107px"></asp:dropdownlist></TD>
			<TD width="12"></TD>
			<TD width="100"><asp:label id="lblReportType" runat="server"><u>R</u>eport Type:</asp:label></TD>
			<td colSpan="3"><asp:dropdownlist id="reportPointList" accessKey="T" runat="server" align="left" cssclass="ndbTextBox" autopostback="True"
					width="256px" onselectedindexchanged="reportPointList_SelectedIndexChanged"></asp:dropdownlist></td>
		</tr>
		<tr>
			<TD width="544" colSpan="5" height="18"></TD>
		</tr>
		<tr>
			<TD width="100" height="26"><U>F</U>iscal Year:</TD>
			<TD width="231" height="26"><asp:dropdownlist id="fiscalYearList" accessKey="F" runat="server" cssclass="ndbTextBox" width="226px"></asp:dropdownlist></TD>
			<TD width="12" height="26"></TD>
			<TD width="100" height="26"></TD>
			<TD width="107" height="26"></TD>
		</tr>
		<tr>
			<TD width="100" height="23"><U>R</U>egion:</TD>
			<TD width="231" height="23"><asp:dropdownlist id="regionList" accessKey="R" runat="server" cssclass="ndbTextBox" width="226px"
					autopostback="True" onselectedindexchanged="regionList_SelectedIndexChanged"></asp:dropdownlist></TD>
			<TD width="12" height="23"></TD>
			<TD width="100" height="23"></TD>
			<TD width="107" height="23"></TD>
		</tr>
		<tr>
			<TD width="100" height="23"><U>S</U>tate:</TD>
			<TD width="231" height="23"><asp:dropdownlist id="stateList" accessKey="S" runat="server" cssclass="ndbTextBox" width="227px"></asp:dropdownlist></TD>
			<TD width="12" height="23"></TD>
			<TD width="100" height="23"></TD>
			<TD width="107" height="23"></TD>
		</tr>
		<tr>
			<TD width="100" height="23"><U>L</U>ist Type:</TD>
			<TD width="231" height="23"><asp:radiobuttonlist id="ListType" runat="server" AutoPostBack="True" RepeatDirection="Horizontal" onselectedindexchanged="ListType_SelectedIndexChanged">
					<asp:ListItem Value="ByState" Selected="True">By State</asp:ListItem>
					<asp:ListItem Value="ByProgram">By Program</asp:ListItem>
				</asp:radiobuttonlist></TD>
			<TD width="12" height="23"></TD>
			<TD width="100" height="23"></TD>
			<TD width="107" height="23"></TD>
		</tr>
		<tr>
			<TD colSpan="5" height="10"></TD>
		<TR>
			<TD width="100"><asp:button id="buttonReport" onclick="ButtonReport_Click" runat="server" cssclass="ndbButton"
					text="Get Report"></asp:button></TD>
			<TD width="231"></TD>
			<TD width="12"></TD>
			<TD width="100"></TD>
			<TD width="107"></TD>
		</TR>
	</TABLE>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
