<%@ Page language="c#" Codebehind="SaveReport.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.SaveReport" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>

<ndb8:tabmenu id="TabMenu" title="Save Report Specification" focusfield="frmReport.txtSpecName" runat="server" />
<ndb8:header id="Header" title="Save Report Specification" runat="server" />


<form id="frmReport" method="post" runat="server">
	<table id="TableReportSpecification" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px"
		cellspacing="0" cellpadding="0" align="left" width="100%" border="0">
		<tr>
			<td width="160"><u>R</u>eport</td>
			<td width="125"><asp:textbox id="txtReport" accesskey="R" runat="server" cssclass="ndbTextBox" width="120" disabled></asp:textbox></td>
			<td width="125">&nbsp;</td>
			<td width="*">&nbsp;</td>
		</tr>
		<TR>
			<TD width="160">Spec <U>N</U>ame <font color="red">(Required)</font></TD>
			<TD colSpan="2">
				<asp:textbox id="txtSpecName" accessKey="N" runat="server" width="240" cssclass="ndbTextBox"></asp:textbox>
			</TD>
			<TD>
				<asp:RequiredFieldValidator id="valRequired" runat="server" ControlToValidate="txtSpecName"
					ErrorMessage="" Display="dynamic">Input Specification Name. 
				</asp:RequiredFieldValidator>

				<asp:RegularExpressionValidator runat=server display=dynamic controltovalidate="txtSpecName"  errormessage="" validationexpression=".{1,50}" >
					Specification Name can't exceed 50 chars.
				</asp:RegularExpressionValidator>
			</TD>	
		</TR>
		<tr rowspan = "5" >
			<td width="160"><u>D</u>escription <br/>(Max 500 characters)</td>
			<td colspan="3"><asp:textbox id="txtDescription" accesskey="D" wrap= "true" textmode="MultiLine" rows = "5" runat="server" width="600" cssclass="ndbTextBox"></asp:textbox></td>
		</tr>
		<tr >
			<td width="160">Is <u>S</u>harable</td>
			<td colspan="3"><asp:checkbox id="chkIsSharable" accesskey="S" runat="server" text="Share this specification to public"
					checked="False"></asp:checkbox></td>
		</tr>
		<tr>
			<td width="160" height="23"><asp:label id="lblTime" text="Time" runat="server"></asp:label></td>
			<td width="125" height="23"><asp:textbox id="txtTimeList" accesskey="T" runat="server" cssclass="ndbTextBox" width="120"
					disabled></asp:textbox></td>
			<td colspan="2" height="23">&nbsp;</td>
		</tr>
		<tr>
			<td colspan="4">&nbsp;</td>
		</tr>
		<tr align="left" height="40">
			<td colspan="4">
			 <asp:button class="ndbButton" id="buttonSave" runat="Server" text="Save" onclick="clickSave"></asp:button>
			 <asp:button class="ndbButton" id="buttonCancel" runat="Server" CausesValidation = "false" text="Cancel" onclick="clickCancel"></asp:button>
            </td>
		</tr>
		
		<tr>
			<td width="160"><asp:label id="lblLocation" text="Location" runat="server"></asp:label></td>
			<td width="125"><asp:textbox id="txtLocationList" accesskey="L" runat="server" cssclass="ndbTextBox" width="120"
					disabled></asp:textbox></td>
			<td colspan="2">&nbsp;</td>
		</tr>
		<tr>
			<td width="160"><asp:label id="lblElement" text="Element" runat="server"></asp:label></td>
			<td colspan="3"><asp:textbox id="txtElementList" accesskey="E" runat="server" cssclass="ndbTextBox" width="400"
					disabled></asp:textbox></td>
		</tr>
		<tr>
			<td width="160"><asp:label id="lblRatio" text="Ratio (%)" runat="server"></asp:label></td>
			<td width="125"><asp:textbox id="txtRatio" accesskey="O" runat="server" cssclass="ndbTextBox" width="120" disabled></asp:textbox></td>
			<td colspan="2">&nbsp;</td>
		</tr>
	</table>
	<INPUT id="hiddenMessage" type="hidden" runat="server" NAME="hiddenMessage">
	<INPUT id="hiddenLink" type="hidden" runat="server" NAME="hiddenLink">
	
	<script type="text/javascript">
	var vMessage =document.getElementById("hiddenMessage").value;
	if (vMessage == "ConfirmOverwrite"){
		var vMsgText = "A report specification of the same name already exists.\n\n";
                vMsgText = vMsgText + "Do you want to overwrite the existing report specification?";
		if (confirm(vMsgText)){
			//location.href = "SaveReport.aspx?" + vMessage;
			document.frmReport.submit();
		}
	}
	else if (vMessage == "BlockDuplicate"){
		var vMsgText = "A shared report specification of the same name already exists.\n\n";
                vMsgText = vMsgText + "Please enter a different name for this report specification.";
		alert(vMsgText);
	}
	else if (vMessage.length > 0){
		alert(vMessage);
		location.href = document.getElementById("hiddenLink").value;
	}
	</script>
  
</form>

<ndb8:footer id="Footer" runat="server" />
