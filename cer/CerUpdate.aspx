<%@ Page language="c#" Codebehind="CerUpdate.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Cer.CerUpdate" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Update CR" runat="server" tabid="10"></ndb8:tabmenu><ndb8:header id="Header" title="Update CR" runat="server"></ndb8:header>
<style>
.OrangeRed { FONT: 12pt arial; COLOR: orangered }
</style>
<form id="CerUpdate" method="post" runat="server">
	<table id="Table1" cellspacing="1" cellpadding="1px" width="666" border="0">
			<tr>
				<td nowrap align="left" width="205">Date:</td>
				<td nowrap align="left" width="225"><asp:textbox id="dDateText" runat="server" width="80px" font-bold="True" enabled="False" wrap="False"></asp:textbox></td>
				<td nowrap align="right" width="98"><asp:label id="CerNumber_l" runat="server" enabled="False">CR Number:</asp:label></td>
				<td nowrap align="left"><asp:textbox id="CerNumber" runat="server" enabled="False" visible="False" width="126px"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">SRP CR No. (if applicable):</td>
				<td nowrap align="left" width="225"><asp:textbox id="SRPCERNo" runat="server" width="208px"></asp:textbox></td>
				<td nowrap align="left" width="98"></td>
				<td nowrap align="left"></td>
			</tr>
			<tr>
				<td nowrap align="left" valign="middle" width="205">Service Requested:</td>
				<td nowrap align="left" valign="middle" colspan="3"><asp:radiobuttonlist id="ServiceRequested" runat="server"></asp:radiobuttonlist></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Previous CR No. (if applicable):</td>
				<td nowrap align="left" width="225"><asp:textbox id="PreviousCERNo" runat="server" width="208px"></asp:textbox></td>
				<td nowrap align="right" width="98">Date Required:</td>
				<td nowrap align="left"><asp:textbox id="DateRequired" runat="server" width="126px" maxlength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Other System(s) Affected:</td>
				<td nowrap align="left" colspan="3"><asp:textbox id="OtherSystemAffected" runat="server" width="456px"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Priority of Request:</td>
				<td nowrap align="left" colspan="3"><asp:radiobuttonlist id="PriorityOfRequest" runat="server"></asp:radiobuttonlist></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Referred&nbsp;by:</td>
				<td nowrap align="left" width="225"><asp:dropdownlist id="ReferredBy" runat="server" width="208px"></asp:dropdownlist></td>
				<td nowrap align="right" width="98">Division:&nbsp;</td>
				<td nowrap align="left"><asp:textbox id="Division" runat="server" width="126px"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Email Address:</td>
				<td nowrap align="left" width="225"><asp:textbox id="EmailAddress" runat="server" width="208px" ondatabinding="Page_Load"></asp:textbox></td>
				<td nowrap align="right" width="98">Phone:&nbsp;</td>
				<td nowrap align="left"><asp:textbox id="Phone" runat="server" width="126px"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Program/Report No.:</td>
				<td nowrap align="left" width="225"><asp:textbox id="ProgramReportNumber" runat="server" width="208px"></asp:textbox></td>
				<td nowrap align="left" colspan="2"><asp:radiobuttonlist id="Frequency" runat="server" repeatdirection="Horizontal" style="width:auto"></asp:radiobuttonlist>&nbsp;&nbsp;
					<asp:textbox id="c_yr" runat="server" width="90px" ></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">FNS Form(s):</td>
				<td nowrap align="left" colspan="3"><asp:textbox id="FNSforms" runat="server" width="456px" ></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Data Element(s):</td>
				<td nowrap align="left" colspan="3"><asp:textbox id="DataElements" runat="server" width="456px" name="DataElements" textmode="Multiline"
						rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Source Document:</td>
				<td nowrap align="left" colspan="3"><asp:textbox id="SourceDocument" runat="server" width="456px" name="SourceDocument" textmode="Multiline"
						rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Brief Summary:</td>
				<td nowrap align="left" colspan="3"><asp:textbox id="BriefSummary" runat="server" width="456px" name="BriefSummary" textmode="Multiline"
						rows="1" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Details:</td>
				<td nowrap align="left" colspan="3"><asp:textbox id="Details" runat="server" width="456px" name="Details" textmode="Multiline" rows="3" Font-Names="Arial" style ="white-space: pre-wrap; " ></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Attachment:</td>
				<td nowrap align="left" colspan="2"><asp:textbox id="Attachment_text" runat="server" Enabled="False" width="320px"></asp:textbox></td>
				<td nowrap align="left"><asp:hyperlink id="Attachment_Hyperlink" runat="server" target="_new" navigateurl="CerList.aspx">View Attachment</asp:hyperlink></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="2">Retest Comment:</td>
				<td nowrap align="right">Retest Date:</td>
				<td nowrap align="left"><asp:textbox id="RetestCommentDate" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="4"><asp:textbox id="RetestComment" runat="server" width="663px" textmode="Multiline" rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Retested by:</td>
				<td nowrap align="left" width="225"><asp:textbox id="RetestedBy" runat="server" width="208px"></asp:textbox></td>
				<td nowrap align="left" colspan="2"></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Approved by:</td>
				<td nowrap align="left" width="225"><asp:textbox id="ApprovedBy" runat="server" width="208px"></asp:textbox></td>
				<td nowrap align="right" width="98">Approved Date:</td>
				<td nowrap align="left"><asp:textbox id="ApprovedDate" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" width="205" height="47">
					<asp:button id="CER_delete" runat="server" text="Delete" onclick="CER_delete_Click"></asp:button></td>
				<td nowrap align="left" colspan="3" height="47"></td>
			</tr>
			<tr>
				<td nowrap colspan="4" valign="middle" height="10"><hr>
				</td>
			</tr>
			<tr>
				<td nowrap align="left" valign="middle" colspan="4" height="25"><b>
						<asp:Label id="lblContractorUseOnly" runat="server" cssClass="OrangeRed" Width="280px" Height="11px"
							Font-Bold="True" Font-Italic="True">Contractor Use Only</asp:Label></b></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="4">&nbsp;</td>
			</tr>
			<tr>
				<td nowrap align="left" width="205">Distribute&nbsp;to:</td>
				<td nowrap align="left" width="225"><asp:dropdownlist id="DistributeTo" runat="server" width="208px"></asp:dropdownlist></td>
				<td nowrap align="right" width="98">Date Received:</td>
				<td nowrap align="left"><asp:textbox id="DateReceived" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			<tr>
				<td nowrap align="left" width="205" height="44">Status:</td>
				<td nowrap align="left" colspan="3" height="44">
<asp:RadioButton id=Status1 runat="server" Text="Not Reviewed" GroupName="Status"></asp:RadioButton>
<asp:RadioButton id=Status2 runat="server" Text="Pending" GroupName="Status"></asp:RadioButton>
<asp:RadioButton id=Status3 runat="server" Text="In Progress" GroupName="Status"></asp:RadioButton>
<asp:RadioButton id=Status4 runat="server" Text="Wait for Retest" GroupName="Status"></asp:RadioButton>
<asp:RadioButton id=Status5 runat="server" Text="Completed" GroupName="Status"></asp:RadioButton></td>
			</tr>
			<tr>
				<td colspan="4" height="5"></td>
			</tr>
			<tr>
				<td nowrap align="left" valign="bottom" colspan="2"><font face="arial" size="2">Mainframe 
						Data Storage Resolution </font>
				</td>
				<td nowrap align="right" width="98">Date:</td>
				<td nowrap align="left"><asp:textbox id="MainFrameDate" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="4"><asp:textbox id="MainFrameResolution" runat="server" width="663px" textmode="MultiLine" rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td colspan="4" height="9"></td>
			</tr>
			<tr>
				<td nowrap align="left" valign="bottom" colspan="2"><font face="arial" size="2">PID 
						User Interface Resolution</font></td>
				<td nowrap align="right" width="98">Date:</td>
				<td nowrap align="left"><asp:textbox id="PIDDate" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="4"><asp:textbox id="PIDResolution" runat="server" width="663px" textmode="MultiLine" rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td colspan="4" height="9"></td>
			</tr>
			<tr>
				<td nowrap align="left" valign="bottom" colspan="2"><font face="arial" size="2">Backend 
						Process Resolution</font></td>
				<td nowrap align="right" width="98">Date:</td>
				<td nowrap align="left"><asp:textbox id="BackendDate" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="4"><asp:textbox id="BackendResolution" runat="server" width="663px" textmode="MultiLine" rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td colspan="4" height="9"></td>
			</tr>
			<tr>
				<td nowrap align="left" valign="bottom" colspan="2"><font face="arial" size="2">Frontend 
						Process Resolution</font></td>
				<td nowrap align="right" width="98">Date:</td>
				<td nowrap align="left"><asp:textbox id="FrontendDate" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="4"><asp:textbox id="FrontendResolution" runat="server" width="663px" textmode="MultiLine" rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td colspan="4" height="9"></td>
			</tr>
			<tr>
				<td nowrap align="left" valign="bottom" colspan="2"><font face="arial" size="2">Conclusion</font></td>
				<td nowrap align="right" width="98">Date:</td>
				<td nowrap align="left"><asp:textbox id="ConclusionDate" runat="server" width="126px" MaxLength="10"></asp:textbox></td>
			</tr>
			<tr>
				<td nowrap align="left" colspan="4"><asp:textbox id="Conclusion" runat="server" width="663px" textmode="MultiLine" rows="2" Font-Names="Arial" style ="white-space: pre-wrap; "></asp:textbox></td>
			</tr>
			<tr>
				<td colspan=4>&nbsp;<INPUT type="hidden" id="hiddenMessage" runat="server" NAME="hiddenMessage"></td>
			</tr>
			<tr>
			    <td colspan=4>
					<table>
					<tr>
						<td valign=top align=left><asp:button id="Submit" runat="server" text="Submit" onclick="Submit_Click"></asp:button></td>
						<td>&nbsp;&nbsp;</td>
						<td><asp:Label id="lblMessage" runat="server" Width="576px"></asp:Label></td>
					</tr>
					</table>
			    </td>
			</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer></TD></TR></TBODY></TABLE></FORM>
<script language="javascript">
function validateLength(oSrc, args)
{	args.IsValid = (args.Value.length < 21);
}
function ErrorTextLength(oSrc, args)
{	args.IsValid = (args.Value.length < 201);
}
function NotestTextLength(oSrc, args)
{	args.IsValid = (args.Value.length < 2001);
}
function back_main(vst_url)
{
	top.location.href = vst_url;
}
function goto_menu(vst_url_menu){
	top.location.href = vst_url_menu;
}
function LTrim(str) {
	for (var i=0; str.charAt(i)==" "; i++);
	return str.substring(i,str.length);
	}
function RTrim(str) {
	for (var i=str.length-1; str.charAt(i)==" "; i--);
	return str.substring(0,i+1);
	}
function Trim(str) {
	return LTrim(RTrim(str));
	}
function Confirm_CER_Deletion(){
   return confirm('Are you sure you wish to delete this CR?');
}
function IsDate(dateStr) {
  var datePat = /^(\d{1,2})(\/|-)(\d{1,2})(\/|-)(\d{4})$/;
  var matchArray = dateStr.match(datePat);

  if (matchArray == null) 
     return false;

   month = matchArray[1];
   day = matchArray[3];
   year = matchArray[5];

   if (month < 1 || month > 12) {
      return false;
   }

   if (day < 1 || day > 31) {
      return false;
   }

   if ((month==4 || month==6 || month==9 || month==11) && day==31) {
      return false;
   }

   if (month == 2) {
      var isleap = (year % 4 == 0 && (year % 100 != 0 || year % 400 == 0));
      if (day > 29 || (day==29 && !isleap)) {
         return false;
      }
   }
    
   return true;
}
function IsEmail(emailAddress) {
   var re = /^(([^<>()[\]\\.,;:\s@\"]+(\.[^<>()[\]\\.,;:\s@\"]+)*)|(\".+\"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/
   return re.test(emailAddress);
}
function IsNumeric(sText)
{
   var ValidChars = "0123456789.";
   var IsNumber=true;
   var Char;

 
   for (i=0; i<sText.length && IsNumber==true; i++) 
      { 
      Char = sText.charAt(i); 
      if (ValidChars.indexOf(Char) == -1) 
         {
         IsNumber = false;
         }
      }
   return IsNumber;
}
function ValidateSubmit(){
   var vSRPCERNo = document.forms.CerUpdate.SRPCERNo;
   var vPreviousCERNo = document.forms.CerUpdate.PreviousCERNo;
   var vDateRequired = document.forms.CerUpdate.DateRequired;
   var vEmailAddress = document.forms.CerUpdate.EmailAddress;
   var vYear = document.forms.CerUpdate.c_yr;
   var vBriefSummary = document.forms.CerUpdate.BriefSummary;
   var vRetestCommentDate = document.forms.CerUpdate.RetestCommentDate;
   var vApprovedDate = document.forms.CerUpdate.ApprovedDate;
   var vDistributeDate = document.forms.CerUpdate.DistributeDate;
   var vMainFrameDate = document.forms.CerUpdate.MainFrameDate;
   var vBudgetUpdateDate = document.forms.CerUpdate.BudgetUpdateDate;
   var vBackendDate = document.forms.CerUpdate.BackendDate;
   var vFrontendDate = document.forms.CerUpdate.FrontendDate;
   var vConclusionDate = document.forms.CerUpdate.ConclusionDate;
   
   if (!IsNumeric(vPreviousCERNo.value)){
      alert("Previous CR No. must be numeric.");
      vPreviousCERNo.select();
      vPreviousCERNo.focus();
      return false;
   }

   if (!IsNumeric(vSRPCERNo.value)){
      alert("SRP CR No. must be numeric.");
      vSRPCERNo.select();
      vSRPCERNo.focus();
      return false;
   }

   if (Trim(vDateRequired.value) != "")
      if (!IsDate(vDateRequired.value)){
         alert("Date Required is invalid.\n\nDate must be entered as MM/DD/YYYY.");
		 vDateRequired.select();        
		 vDateRequired.focus();
         return false;
      }

   if (Trim(vEmailAddress.value) == '') {
      alert("Please enter Email Address.");
      vEmailAddress.select();
      vEmailAddress.focus();
      return false;
   }
   if (!IsEmail(vEmailAddress.value)){
      alert("Invalid Email Address.");
      vEmailAddress.select();
      vEmailAddress.focus();
      return false;
   }
   
   if (Trim(vBriefSummary.value) == '') {
      alert("Please enter a brief summary for this CR.");
      vBriefSummary.select();
      vBriefSummary.focus();
      return false;
   }
      
   if (Trim(vRetestCommentDate.value) != "")
      if (!IsDate(vRetestCommentDate.value)){
         alert("Invalid Retest Date value.\n\nDate must be entered as MM/DD/YYYY.");
         vRetestCommentDate.select();
         vRetestCommentDate.focus();
         return false;
      }
   if (Trim(vApprovedDate.value) != "")   
      if (!IsDate(vApprovedDate.value)){
         alert("Invalid Approved Date value.\n\nDate must be entered as MM/DD/YYYY.");
         vApprovedDate.select();
         vApprovedDate.focus();
         return false;
      }
   /*if (Trim(vDistributeDate.value) != "")   
      if (!IsDate(vDistributeDate.value)){
         alert("Invalid Date Received value.\n\nDate must be entered as MM/DD/YYYY.");
         vDistributeDate.select();
         vDistributeDate.focus();
         return false;
      }*/
   if (Trim(vMainFrameDate.value) != "")   
      if (!IsDate(vMainFrameDate.value)){
         alert("Invalid date value for Mainframe Data Storage Resolution.\n\nDate must be entered as MM/DD/YYYY.");
         vMainFrameDate.select();
         vMainFrameDate.focus();
         return false;
      }
   /*if (Trim(vBudgetUpdateDate.value) != "")   
      if (!IsDate(vBudgetUpdateDate.value)){
         alert("Invalid date value for PID User Interface Resolution.\n\nDate must be entered as MM/DD/YYYY.");
         vBudgetUpdateDate.select();
         vBudgetUpdateDate.focus();
         return false;
      }*/
   if (Trim(vBackendDate.value) != "")   
      if (!IsDate(vBackendDate.value)){
         alert("Invalid date value for Backend Process Resolution.\n\nDate must be entered as MM/DD/YYYY.");
         vBackendDate.select();
         vBackendDate.focus();
         return false;
      }
   if (Trim(vFrontendDate.value) != "")
      if (!IsDate(vFrontendDate.value)){
         alert("Invalid date value for Frontend Process Resolution.\n\nDate must be entered as MM/DD/YYYY.");
         vFrontendDate.select();
         vFrontendDate.focus();
         return false;
      }
   if (Trim(vConclusionDate.value) != "")   
      if (!IsDate(vConclusionDate.value)){
         alert("Invalid date value for Conclusion.\n\nDate must be entered as MM/DD/YYYY.");
         vConclusionDate.select();
         vConclusionDate.focus();
         return false;
      }
   
   return true;
}	

var vMessage = document.forms.CerUpdate.hiddenMessage;
if (vMessage.value != ""){
   alert(vMessage.value);
   document.forms.CerUpdate.hiddenMessage.value = "";
}
</script>
</TR></TBODY></TABLE></FORM>
