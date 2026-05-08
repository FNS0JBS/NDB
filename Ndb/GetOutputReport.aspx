<%@ Page language="c#" Codebehind="GetOutputReport.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.GetOutputReport" %>


<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Output Report" tabid="6" runat="server"></ndb8:tabmenu><ndb8:header id="Header" title="Output Report" runat="server"></ndb8:header><LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet"><LINK href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
		<script src="../scripts/tabpane.js" type="text/javascript"></script>
		<script src="../scripts/treeview.js" type="text/javascript"></script>
		<script type="text/javascript">

function getReport() {

	var t = ""; l = ""; e = ""; bp = ""; tDesc = ""; lDesc = "";
	var msg = "";
	if (locationGroup.minNumber > 0 && (locationGroup.criterias == null || locationGroup.criterias.length < locationGroup.minNumber)) 
		msg += 'Location: Require at least ' + locationGroup.minNumber + ' Location Criteria.   \n';
	if (timeGroup.minNumber > 0 && (timeGroup.criterias == null || timeGroup.criterias.length < timeGroup.minNumber))
		msg += 'Time: Require at least ' + timeGroup.minNumber + ' Time Criteria.   \n';
	if (elementGroup.minNumber > 0 && (elementGroup.criterias == null || elementGroup.criterias.length < elementGroup.minNumber)) 
		msg += 'Element: Require at least ' + elementGroup.minNumber + ' Element Criteria.   \n';
	if (projectGroup.minNumber > 0 && (projectGroup.criterias == null || projectGroup.criterias.length < projectGroup.minNumber)) 
		msg += 'Project: Require at least ' + projectGroup.minNumber + ' Project Criteria.   \n';

	if ((document.getElementById("selectFiscalYear") != null) && 
		(document.getElementById("selectQuarter") != null) && (document.getElementById("selectQuarter").style.visibility !="hidden") &&
		((document.getElementById("selectFiscalYear").selectedIndex <= 0 && document.getElementById("selectQuarter").selectedIndex > 0)
		 || (document.getElementById("selectFiscalYear").selectedIndex > 0 && document.getElementById("selectQuarter").selectedIndex <= 0)
		)) 
		msg += 'Report Time: select both Report Year and Quarter, or leave both blank.   \n';


	/*if (document.getElementById("selectFiscalYear") != null) {
	var selectFiscalYear = document.getElementById("selectFiscalYear");
	var selectQuarter = document.getElementById("selectQuarter");
		if (document.URL.indexOf("SNFA021R1") != 1) {
	   if (selectFiscalYear.selectedIndex <= 0)
			  if (selectQuarter != null && selectQuarter.selectedIndex <= 0)
				 msg += 'Fiscal Year: Require 1 Fiscal Year Criteria and 1 Quarter Criteria.   \n';
			  else
				 msg += 'Fiscal Year: Require 1 Fiscal Year Criteria.   \n';
	   else if (selectQuarter != null && selectQuarter.selectedIndex <= 0)
			  msg += 'Fiscal Year: Require 1 Quarter Criteria.   \n';
	}
	else if (document.URL.indexOf("SNFA138R1") != 1) {
	   if (selectFiscalYear.selectedIndex <= 0)
		  msg += 'Fiscal Year: Require 1 Fiscal Year Criteria.   \n';
	}
	}*/
	/*else if (document.URL.indexOf("SNFA038LR1") != -1) {
		   alert('selectFiscalYear.selectedIndex = ' + selectFiscalYear.selectedIndex);
	   if (selectFiscalYear.selectedIndex <= 0) {
			  if (selectQuarter.disabled)
			 msg += 'Fiscal Year: Require 1 Fiscal Year Criteria.   \n';
			  else if (selectQuarter.selectedIndex <= 0)
				 msg += 'Fiscal Year: Require 1 Fiscal Year Criteria and 1 Quarter Criteria.   \n';
		   }
		   else if (!selectQuarter.disabled && selectQuarter.selectedIndex <= 0)
			  msg += 'Fiscal Year: Require 1 Quarter Criteria.   \n';
	}*/

 
	if (msg.length > 0) {
		alert(msg); return false;
	}

	if (document.getElementById("inputAdjustedFactor") != null) {
		if (!adjustedFactorCheck()) return false;
		if (!inflatedFactorCheck()) return false;
	}

	if (locationGroup.criterias != null) {
		for (var i = 0; i < locationGroup.criterias.length; i++) {
						if (locationGroup.criterias[i].id == "X") {
			   var AllLocations = document.getElementById("blnAllLocations");	
			   if (AllLocations.value == "Y") {
							 /*
							  * If blnAllLocations equals 'Y', then user is a System Administrator or an AcuSys Contractor
							  * and therefore able to execute any Canned Report for All Locations.  
							  */
							  if (!confirm("Generating Canned Report for 'ALL' locations may take several minutes.  Do you want to proceed?")) {
								 return false;
							  }
			   }		
						   else {
							  /*
							   * If blnAllLocations equals 'N', then user is only able to run certain Canned Reports 
							   * for All Locations.
							   */                              
							  if ((document.URL.indexOf("FSFA012R1") == -1) &&
								  (document.URL.indexOf("FSPA015R2") == -1) &&
								  (document.URL.indexOf("FSPA015R5") == -1) &&
								  (document.URL.indexOf("FSPA016R2") == -1) &&
								  (document.URL.indexOf("FSPA018R1") == -1)) {
								 if (!confirm("Generating Canned Report for 'ALL' locations may take several minutes.  Do you want to proceed?")) {
									return false;
								 }
							  }
						   } 
						}
		}
	}

	
	if (timeGroup.criterias != null) {
		for (var i = 0; i < timeGroup.criterias.length; i++) {
			t += timeGroup.criterias[i].id + ",";
			tDesc += timeGroup.criterias[i].name + ",";
		}
		document.getElementById("txtTime").value = t;
		document.getElementById("txtTimeDesc").value = tDesc;
	}

	if (locationGroup.criterias != null) {
		for (var i = 0; i < locationGroup.criterias.length; i++) {
			l += locationGroup.criterias[i].id + ",";
			lDesc += locationGroup.criterias[i].name + ",";
		}
		document.getElementById("txtLocation").value = l;
		document.getElementById("txtLocationDesc").value = lDesc;
	}
	
	if (elementGroup.criterias != null) {
		for (var i = 0; i < elementGroup.criterias.length; i++) {
			e += elementGroup.criterias[i].id + ",";
		}
		document.getElementById("txtElement").value = e;
	}

	if (projectGroup.criterias != null) {
		for (var i = 0; i < projectGroup.criterias.length; i++) {
			bp += projectGroup.criterias[i].id + ",";
		}
		document.getElementById("txtProject").value = bp;
	}

	document.forms["frmReport"].submit();
}

		</script>
		<form id="frmReport" method="post" runat="server">
			<table id="TableReport" cellSpacing="0" cellPadding="0" width="99%" align="left" border="0">
				<colgroup>
					<col width="49%">
						<col width="2%">
							<col width="49%">
				</colgroup>
				<tr vAlign="top" height="40">
					<td align="right" colSpan="3"><input class="ndbButton" id="GetReport" title="Get Report" accessKey="R" onclick="getReport();"
							type="button" value="Get Report">&nbsp;
					</td>
				</tr>
				<tr>
					<td>
						<div class="tabPane" id="tabPane"><%= locationTab %><%= timeTab %><%= elementTab %><%= projectTab %></div>
					</td>
					<td></td>
					<td vAlign="top">
						<%= locationHead %>
						<!--
			<table cellspacing="0" cellpadding="0" width="100%" bgcolor="#6699cc" border="0">
				<tr><td><img height="20" alt="left curve" src="../images/left_curve.gif" width=10 ></td>
					<td align="middle"><div class="clsReportCriteriaHead" align="center">Report Location(s)</div></td>
					<td align="right"><img height="20" alt="right curve" src="../images/right_curve.gif" width="10" ></td>
				</tr>
			</table>
			<table cellspacing="0" cellpadding="1" width="100%" bgcolor="#6699cc" border="0">
				<tr><td valign="center" align="middle"><div id="tableLocation"></div></td></tr>
			</table><br>
			-->
						<%= timeHead %>
						<!--			
			<table cellspacing=0 cellpadding=0 width="100%" bgcolor=#6699cc border=0>
				<tr>
					<td><img height=20 alt="left curve" src="../images/left_curve.gif" width=10 ></td>
					<td align=middle><div class=clsReportCriteriaHead align=center>Report Period(s)</div></td>
					<td align=right><img height=20 alt="right curve" src="../images/right_curve.gif" width=10 ></td>
				</tr>
			</table>
			<table cellspacing=0 cellpadding=1 width="100%" bgcolor=#6699cc border=0>
				<tr><td valign=center align=middle><div id=tableTime></div></td></tr>
										
			</table><br>
			-->
						<!-- <table id="tableLocation" cellspacing="0" cellpadding="1" width="100%" bgcolor="#eeeeee" border="0">
					<tr><td valign="center"><ul class="clsReportCriteriaBullet"><li type="disc"><font style="color: #003399">Oracleworld Presentations</font></li></ul></td>
						<td valign="center" width="15%"><a href="">Up</a>&nbsp;&nbsp;<a href="">Down</a>&nbsp;&nbsp;<a href="">Edit</a></td>
					</tr>
					<tr><td valign="center"><ul class="clsReportCriteriaBullet"><li type="disc"><font style="color: #003399">Oracleworld Presentations</font></li></ul></td>
						<td valign="center" width="15%"><a href="">Up</a>&nbsp;&nbsp;<a href="">Down</a>&nbsp;&nbsp;<a href="">Edit</a></td>
					</tr>
				</table> -->
						<%= elementHead %>
						<!--
			<table cellspacing=0 cellpadding=0 width="100%" bgcolor=#6699cc border=0>
				<tr><td><img height=20 alt="left curve" src="../images/left_curve.gif" width=10 ></td>
					<td align=middle><div class=clsReportCriteriaHead align=center>Report Element(s)</div></td>
					<td align=right><img height=20 alt="right curve" src="../images/right_curve.gif" width=10 ></td>
				</tr>
			</table>
			<table cellspacing=0 cellpadding=1 width="100%" bgcolor=#6699cc border=0>
				<tr><td valign=center align=middle><div id=tableElement></div></td></tr>
			</table><br>
			-->
						<%= projectHead %>						
						<%= ratioHead %>						
						<%= remarkHead %>						
						<%= factorHead %>						
						<%= fiscalFYQHead %>
					</td>
				</tr>
			</table>
			<br /><br /><br /><br />
			<%= disclaimer %>
			<br />
			<asp:scriptmanager runat="server"></asp:scriptmanager>
			
			<input id="txtTime" type="hidden" name="txtTime"> <input id="txtLocation" type="hidden" name="txtLocation">
			<input id="txtElement" type="hidden" value="123E" name="txtElement"> <input id="txtProject" type="hidden" name="txtProject">
			<input id="blnAllLocations" type="hidden" name="blnAllLocations" runat="server">
			<input id="ExcelWorksheetCount" type="hidden" name="ExcelWorksheetCount" runat="server">
			<input id="minutesToProcess" type="hidden" name="minutestoProcess" runat="server">
			<input id="txtTimeDesc" type="hidden" name="txtTimeDesc"> <input id="txtLocationDesc" type="hidden" name="txtLocationDesc">
			<input id="blnSNCT013Proceed" type="hidden" name="blnSNCT013Proceed" runat="server">
			<input id="cannedReportId" type="hidden" name="cannedReportId" runat="server">
			<iframe id="iFrameTree" style="VISIBILITY: hidden" frameBorder="0"></iframe>
			<script type="text/javascript">
<%= locationTree %><%= timeTree %><%= elementTree %><%= elementFormTree %><%= projectTree %>
setupAllTabs();
<%= locationGroup %><%= timeGroup %><%= elementGroup %><%= projectGroup %>
<%= addCriteria %>
			</script>
			<div id="definition"></div>
			<script type="text/javascript">
Xoffset = 50;
Yoffset = 220;
var skn
var ns6 = document.getElementById&&!document.all
skn = document.getElementById("definition").style
skn.visibility = "visible"
skn.display = "none"
document.onmousemove = get_mouse;

function popup(msg) {
var content="<table width=250 border='1px' bordercolor=black cellpadding=2 cellspacing=0 bgcolor=#FFFF99><td>" + msg + "</font></td></table>";
document.getElementById("definition").innerHTML = content;
skn.display = ''
}

function get_mouse(e){
var x = (ns6) ? e.pageX : event.x + document.body.scrollLeft;
skn.left = x + Xoffset;
var y=(ns6) ? e.pageY : event.y + document.body.scrollTop;
//skn.top = y + Yoffset;
skn.top = document.body.scrollTop+Yoffset;
//window.status = (y + Yoffset);
}

function kill(){
skn.display = "none"
}
function showDefinition(ElementId){
	var newwin = window.open("", "openpage", "resizable=no, scrollbars=yes, width=350,height=400");
	newwin.location = "ElementDefinition.aspx?ElementId=" + ElementId;
	newwin.focus();
}

function ratioCheck(){
	var ratio = document.getElementById("inputRatio");
	if (ratio.value =="" || ratio.value ==null){
		alert("Please Enter Ratio!");
		ratio.focus();
		return;
	}
	var s= ratio.value;
	var i;
	for (i = 0; i < s.length; i++)
	{   
		var c = s.charAt(i);
		if (((c < "0") || (c > "9")) && ( c != ".")){
			alert("Input not valid!");
			ratio.focus();
			return;
		}
	}
	
}

function adjustedFactorCheck(){
	var adjustedFactor = document.getElementById("inputAdjustedFactor");
	if (adjustedFactor.value =="" || adjustedFactor.value ==null){
		alert("Please Enter Adjusted Factor.");
		adjustedFactor.focus();
		return false;
	}
	var s = adjustedFactor.value;
	var i;
	for (i = 0; i < s.length; i++)
		{   
		  var c = s.charAt(i);
		  if (((c < "0") || (c > "9")) && ( c != ".")){
			alert("Adjusted Factor must be a numeric value greater than zero.");
		adjustedFactor.focus();
		adjustedFactor.select();
		return false;
		  }
		}
	if (s <= 0)
	{
	  alert("Adjusted Factor must be greater than zero.");
	  adjustedFactor.focus();
	  adjustedFactor.select();
	  return false;
	}

	return true;
}

function inflatedFactorCheck(){
	var inflatedFactor = document.getElementById("inputInflatedFactor");
	if (inflatedFactor.value =="" || inflatedFactor.value ==null){
		alert("Please Enter Inflated Factor.");
		inflatedFactor.focus();
		return false;
	}
	var s = inflatedFactor.value;
	var i;
	for (i = 0; i < s.length; i++)
		{   
		  var c = s.charAt(i);
		  if (((c < "0") || (c > "9")) && ( c != ".")){
			alert("Inflated Factor must be a numeric value greater than zero.");
			inflatedFactor.focus();
			inflatedFactor.select();
			return false;
		  }
		}
	if (s <= 0)
	{
	  alert("Inflated Factor must be greater than zero.");
	  inflatedFactor.focus();
	  inflatedFactor.select();
	  return false;
	}

	return true;
}

var ExcelWorksheetCount = document.getElementById("ExcelWorksheetCount");
var minutesToProcess = document.getElementById("minutesToProcess");
if (ExcelWorksheetCount.value != "")
{
   var msg = "The canned report you are requesting contains ";
   msg += ExcelWorksheetCount.value + " Excel worksheets and "; 
   msg += "requires at least " + minutesToProcess.value + " minutes ";
   msg += "to generate.  Do you want to proceed?";

   if (confirm(msg))
   {
	 document.getElementById("blnSNCT013Proceed").value = "true";
	 document.forms["frmReport"].submit();   
   }
}
			</script>
            <script>
                //This function is created to open SSRS report viewer in a new window with one hidden parameter.
                function openWindowWithPost(url, name, value)
                {
                    var form = document.createElement('form');
                    form.setAttribute('method', 'post');
                    form.setAttribute('action', url);
                    
                    var hiddenField = document.createElement('input');
                    hiddenField.setAttribute('type', 'hidden');
                    hiddenField.setAttribute('name', name);
                    hiddenField.setAttribute('value', value);
                    form.appendChild(hiddenField);
                    
                    document.body.appendChild(form);                       
                    window.open('', 'MyWindow');
                    form.target = 'MyWindow';
                    form.submit();                 
                    document.body.removeChild(form);
                }

            </script>
		</form>
		<ndb8:footer id="Footer" runat="server"></ndb8:footer>
