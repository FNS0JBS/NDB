<%@ Page language="c#" Codebehind="GeneralSearch.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Submission.GeneralSearch" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Expert Search" runat="server" focusfield="frmSearch.txtProgram"
	tabid="5"></ndb8:tabmenu><ndb8:header id="Header" title="Expert Search" runat="server"></ndb8:header>
<script language="javascript" src="../scripts/tooltip.js"></script>
<form id="frmSearch" method="post" runat="server">
	<table id="TableSearchCriteria" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<tr>
			<td width="161" height="22"><u>P</u>rogram&nbsp;</td>
			<td width="128"><asp:textbox id="txtProgram" onmouseover="showFrame('Program');" accessKey="P" runat="server"
					width="121px" MaxLength="12" cssclass="ndbTextBox"></asp:textbox></td>
			<td width="*" rowSpan="7"><iframe id="frameSample" name="frameSample"  width="650" src="../Help/HelpFile/GeneralHelp.html" frameBorder="1"
					scrolling="yes"></iframe></td>
		</tr>
		<tr>
			<td width="161" height="22"><u>F</u>orm</td>
			<td width="128"><asp:textbox id="txtForm" onmouseover="showFrame('Form');" accessKey="F" runat="server" width="121px" MaxLength="10"
					cssclass="ndbTextBox"></asp:textbox></td>
		</tr>
		<tr>
			<td width="161" height="22"><u>A</u>gency Code</td>
			<td width="128"><asp:textbox id="txtAgency" onmouseover="showFrame('Agency');" accessKey="A" runat="server" width="120" MaxLength="10"
					cssclass="ndbTextBox"></asp:textbox></td>
		</tr>
		<tr>
			<td width="161" height="22">For Opera<u>t</u>ing Period</td>
			<td width="128"><asp:textbox id="txtForCYMonth" onmouseover="showFrame('ForCYMonth');" accessKey="T" runat="server"
					width="120" cssclass="ndbTextBox"></asp:textbox></td>
		</tr>
		<tr>
			<td width="161" height="22">Submitted <U>O</U>n</td>
			<td width="128"><asp:textbox id="txtOnCYMonth" onmouseover="showFrame('OnCYMonth');" accessKey="O" runat="server"
					width="120" cssclass="ndbTextBox"></asp:textbox></td>
		</tr>
		<tr>
			<td width="161" height="22"><u>S</u>ubmission Type</td>
			<td width="128"><asp:textbox id="txtSubmissionType" onmouseover="showFrame('SubmissionType');" accessKey="S"
					runat="server" width="120" MaxLength="10" cssclass="ndbTextBox"></asp:textbox></td>
		</tr>
		<tr>
			<td width="161" height="22"><u>R</u>evision</td>
			<td width="128"><asp:textbox id="txtRevision" onmouseover="showFrame('Revision');" accessKey="R" runat="server"
					width="120" MaxLength="2" cssclass="ndbTextBox"></asp:textbox></td>
		</tr>
		<tr>
			<td width="336" colSpan="2"><asp:checkbox id="chkEstimate" accessKey="E" runat="server" checked="False" text="Include <U>E</U>stimated Submissions"></asp:checkbox>&nbsp;</td>
		</tr>
		<!-- <tr><asp:checkbox id="chkTransform" accesskey="T" runat="server" width="120px" cssclass="ndbTextBox" Text="Transform XSL"></asp:checkbox></td>
			<td></td>
			<td></td>
		</tr> -->
		<tr>
			<td colSpan="3">
				<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
					align="left" border="0">
					<tr align="left" height="40">
						<td width="245" colSpan="2" height="34"><asp:button id="ButtonSearch" runat="server" cssclass="ndbButton" text="Search" onclick="ButtonSearch_Click"></asp:button>&nbsp;
							<asp:button id="ButtonCancel" runat="server" cssclass="ndbButton" text="Cancel" Visible="False"></asp:button></td>
						<td width="*" height="34"><asp:label id="lblGrid" runat="server"></asp:label>&nbsp;</td>
					</tr>
					<tr height="20">
						<td colSpan="3">&nbsp;<asp:textbox id="txtSortField" runat="server" visible="False"></asp:textbox><asp:textbox id="txtSortOrder" runat="server" visible="False"></asp:textbox></td>
					</tr>
					<tr>
						<td colSpan="3"><asp:datagrid id="gridSearch" runat="server" onsortcommand="SortCommand" allowsorting="True" onpageindexchanged="PageIndexChange"
								allowpaging="True" autogeneratecolumns="False" onitemcreated="ItemCreated" onitemdatabound="ItemDataBound"
								cellpadding="3" bordercolor="#E7E7FF" borderstyle="None" borderwidth="1px" backcolor="White" gridlines="Horizontal" onselectedindexchanged="gridSearch_SelectedIndexChanged">
								<AlternatingItemStyle BackColor="#F7F7F7"></AlternatingItemStyle>
								<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
								<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
								<Columns>
									<asp:BoundColumn Visible="False" DataField="SubmissionId" HeaderText="Id"></asp:BoundColumn>
									<asp:BoundColumn DataField="ProgramId" SortExpression="S.ProgramId" HeaderText="Program">
										<ItemStyle Width="110px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="FormName" SortExpression="S.FormId" HeaderText="Form">
										<ItemStyle Width="100px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="Version" HeaderText="Version"></asp:BoundColumn>
									<asp:BoundColumn DataField="AgencyId" SortExpression="S.AgencyId" HeaderText="Agency">
										<ItemStyle Width="75px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="ForCYMonth" SortExpression="S.ForCYMonth" HeaderText="For">
										<ItemStyle Width="65px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="OnCYMonth" SortExpression="S.OnCYMonth" HeaderText="Sub/On">
										<ItemStyle Width="65px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="SubmissionTypeId" SortExpression="S.SubmissionTypeId" HeaderText="Type">
										<ItemStyle Width="60px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Revision" SortExpression="S.Revision" HeaderText="Rev."></asp:BoundColumn>
									<asp:BoundColumn DataField="StatusId" HeaderText="Status"></asp:BoundColumn>
									<asp:BoundColumn DataField="SignDate" HeaderText="SignDate" DataFormatString="{0:d}"></asp:BoundColumn>
									<asp:BoundColumn DataField="StampDate" HeaderText="StampDate" DataFormatString="{0:d}"></asp:BoundColumn>
									<asp:BoundColumn DataField="ProcessDate" HeaderText="UpdateDate" DataFormatString="{0:d}"></asp:BoundColumn>
									<asp:BoundColumn DataField="LastUpdateUserId" HeaderText="UpdateBy"></asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="FormId" HeaderText="FormId"></asp:BoundColumn>
									<asp:TemplateColumn>
										<ItemTemplate>
											<!--	<asp:hyperlink runat="server" text="Xml" navigateurl='<%# "getsubmission.aspx?id=" + DataBinder.Eval(Container, "DataItem.SubmissionId", "{0}") + "&form=" + DataBinder.Eval(Container, "DataItem.FormId") + "&type=xml" %>' id="Hyperlink1" cssClass="gridLink">
											</asp:hyperlink>--></ItemTemplate>
									</asp:TemplateColumn>
								</Columns>
								<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
							</asp:datagrid></td>
					</tr>
				</table>
				<script language="javascript">
var newwindow = '';
function popitup(url, section) {
	section = (section != null) ? section : '';
	url = '../Help/Help.aspx?url=../Help/HelpFile/' + url + '&section=' + section;
	if (newwindow != null && !newwindow.closed && newwindow.location)
		newwindow.location.href = url;
	else {
		newwindow=window.open(url, 'name', "resizable=yes,scrollbars=yes,width=450,height=600,status=no,toolbar=no,status=no,directories=no,menubar=no");
		if (!newwindow.opener) newwindow.opener = self;
	}
	if (window.focus) {newwindow.focus()}
	return false;
}

function closePopup() {
    if (newwindow != null) {
        if (!newwindow.closed) {
            newwindow.close();
        }
        newwindow = null;
    }
}

                    function showFrame(str) {
                        if (str == "Program"||str == "Form")
                        {
                            var path = "../Help/HelpFile/"+str+"Help.aspx";
		document.getElementById('frameSample').src = path;
                        }
                        else
	if (str != "None")
	{
		var path = "../Help/HelpFile/" + str + "Help.html";
		document.getElementById('frameSample').src = path;
	}
	else
		document.getElementById('frameSample').src="../Help/HelpFile/GeneralHelp.html";
}
				</script>
			</td>
		</tr>
	</table>
</form>
<P><ndb8:footer id="Footer" runat="server"></ndb8:footer></P>
<P>&nbsp;</P>
<P align="justify">&nbsp;</P>
