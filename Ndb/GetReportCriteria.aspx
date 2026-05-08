<%@ Page language="c#" Codebehind="GetReportCriteria.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.GetReportCriteria" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Report Criteria" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" runat="server"></ndb8:header>
<link href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<link href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
		<script src="../scripts/tabpane.js" type="text/javascript"></script>
		<script src="../scripts/treeview.js" type="text/javascript"></script>
		<script type="text/javascript">


	function setCriteriaCookies(){

			var timeCookie, locationCookie, elementCookie, ratioCookie;
			setOneCriteria(timeGroup, "timeCookie", timeCookie);
			setOneCriteria(locationGroup,"locationCookie", locationCookie);
			setOneCriteria(elementGroup, "elementCookie", elementCookie);
			setOneValueCookie("reportIdCookie", "<%= reportIdCookie %>");
			setOneValueCookie("currentSession", getOneCookie("ASP.NET_SessionId"));
			//alert(document.cookie);
			// ratio Cookie should be treated differently
			if (document.getElementById("inputRatio")){
				//alert("ratio defined");
				setOneValueCookie("ratioCookie", document.getElementById("inputRatio").value);
			}else{
				//alert("ratio undefined");
				setOneValueCookie("ratioCookie", "");
			}
			
			//alert(document.cookie);

	}

	function setOneValueCookie(cookieName, cookieValue){
		var theCookie = cookieName + "="+escape(cookieValue);
		document.cookie= theCookie;
	}
	
	function setOneCriteria(criteriaGroup, cookieName, theCookie){
	
		var descriptionString="";
		if ( criteriaGroup.criterias != null){
			for ( var i = 0; i<criteriaGroup.criterias.length; i++){
				descriptionString += criteriaGroup.criterias[i].id + ",";
			}
			descriptionString += "@";
			for ( var i = 0; i<criteriaGroup.criterias.length; i++){
				descriptionString += criteriaGroup.criterias[i].name + "^";
			}
		}
		theCookie = cookieName + "="+ escape(descriptionString);
		document.cookie = theCookie;
	}
	
	
  	function getCriteriaCookies(){
			
			//alert(document.cookie);
			var reportIdCookie=getOneCookie("reportIdCookie");
			if (reportIdCookie == "<%= reportIdCookie%>" && getOneCookie("currentSession") == getOneCookie("ASP.NET_SessionId") ){
				//alert("Start reading cookies...");
				//alert(document.cookie);

				readOneCriteria(timeGroup,"timeCookie");
				if (timeGroup != null)
					tc = timeGroup;
				readOneCriteria(locationGroup, "locationCookie");
				readOneCriteria(elementGroup, "elementCookie");
				
				//sepcial action for ratio
				var ratio = getOneCookie("ratioCookie");
				if (ratio.length > 0){
					document.getElementById("inputRatio").value = ratio;
				}
			
				//alert("Finish reading cookies....");
			}

			
	}

	function readOneCriteria(criteriaGroup, cookieName){
			
			var cookieString = getOneCookie(cookieName);
			if (cookieString.length > 0){
			
				var cookieString_split = cookieString.split("@");
				var the_ids = cookieString_split[0].split(",");
				var the_descriptions = cookieString_split[1].split("^");
					
				for ( var i = 0; i< the_ids.length-1 ; i++){
					criteriaGroup.addCriteria(new criteria(the_ids[i],the_descriptions[i]));
                }
                criteriaGroup.draw();

			}
	  }
	  
	  	function getOneCookie(cookieName){
	
			var the_cookie_split = document.cookie.split(";");
			var part_of_split, find_name;
	
			for ( var loop=0;loop<the_cookie_split.length;loop++) {
				part_of_split = unescape(the_cookie_split[loop]);
				find_name = part_of_split.indexOf(cookieName);
				if (find_name!=-1) {
					break;
				}
			}
			
			var return_string="";
			if ( find_name == -1 || part_of_split.length<=(cookieName.length+1)){
				return return_string;
			}else {
				var final_split = part_of_split.split("=");
				if ( final_split.length > 1 ){
					return_string = final_split[1];
				}
					
				return return_string;
			}
	}






function getReport(action) {

	var t = ""; l = ""; e = "";
	var msg = "";
	if (locationGroup.minNumber > 0 && (locationGroup.criterias == null || locationGroup.criterias.length < locationGroup.minNumber)) 
		msg += 'Location: Require at least ' + locationGroup.minNumber + ' Location Criteria.   \n';
	if (timeGroup.minNumber > 0 && (timeGroup.criterias == null || timeGroup.criterias.length < timeGroup.minNumber))
		msg += 'Time: Require at least ' + timeGroup.minNumber + ' Time Criteria.   \n';
	if (elementGroup.minNumber > 0 && (elementGroup.criterias == null || elementGroup.criterias.length < elementGroup.minNumber)) 
		msg += 'Element: Require at least ' + elementGroup.minNumber + ' Element Criteria.   \n';

    //CR 1727 for multiple grant year report.
    if (document.getElementById("timeList") != null && document.getElementById("timeList").visibility != "hidden" && document.getElementById("timeList").value == "")
        msg += "Report Time: Please select a quarter.\n";

    if (msg.length > 0) {
		alert(msg); return false;
	}

    
    //CR 1727
    if ((document.getElementById("selectFiscalYear") != null) && 
		(document.getElementById("selectQuarter") != null) && (document.getElementById("selectQuarter").style.visibility !="hidden") &&
		((document.getElementById("selectFiscalYear").selectedIndex <= 0 && document.getElementById("selectQuarter").selectedIndex > 0)
		 || (document.getElementById("selectFiscalYear").selectedIndex > 0 && document.getElementById("selectQuarter").selectedIndex <= 0)
		)) 
        msg += 'Report Time: select both Report Year and Quarter, or leave both blank.   \n';
    

	if (timeGroup.criterias != null) {
		for (var i = 0; i < timeGroup.criterias.length; i++) {
			t += timeGroup.criterias[i].id + ",";
		}
	}
	document.getElementById("txtTime").value = t;


	if (locationGroup.criterias != null) {
		for (var i = 0; i < locationGroup.criterias.length; i++) {
			l += locationGroup.criterias[i].id + ",";
		}
	}
	document.getElementById("txtLocation").value = l;

	if (elementGroup.criterias != null) {
		for (var i = 0; i < elementGroup.criterias.length; i++) {
			e += elementGroup.criterias[i].id + ",";
		}
	}
	document.getElementById("txtElement").value = e;
	
	document.getElementById("txtAction").value = (action == null) ? "G" : action;
	setCriteriaCookies();
	
	document.forms["frmReport"].submit();
}

		</script>
		<form id="frmReport" method="post" runat="server">
			<table id="TableReport" cellspacing="0" cellpadding="0" width="99%" align="left" border="0">
				<colgroup>
					<col width="49%">
						<col width="2%">
							<col width="49%">
				</colgroup>
				<tr valign="top" height="40">
					<td align="left  ">
						Note: For element selection, first selectable level is compatible with NDB7.
					</td>
					<td colspan="2" align="right">
						<input class="ndbButton" id="GetReport" title="Get Report" accesskey="R" onclick="getReport();"
							type="button" value="Get Report">&nbsp; <input class="ndbButton" id="SaveReport" title="Save Specs" accesskey="S" onclick="getReport('S');"
							type="button" value="Save Specs">&nbsp;
						<%= SS2RawDataButton %>
					<td></td>
				</tr>
				<tr>
					<td>
                        <!--<input type="checkbox" id="chk366A" name="chk366A" onclick="update366Atime();">Show 
						SNAP 366A / SNAP-TERR-RELIEF 366ADR Projections 
                        -->
                        <%=chk366A %>
						<%=chkPIDB%>
                        
					</td>
				</tr>
				<tr>
					<td valign="top">
						<div class="tabPane" id="tabPane"><%= locationTab %><%= timeTab %><%= elementTab %></div>
					</td>
					<td></td>
					<td valign="top">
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
			<%= ratioHead %>
                        <%= fiscalFYQHead %>
            
		</td>
	</tr>
</table>

<input type="hidden" id="txtTime" name="txtTime" value="">
<input type="hidden" id="txtLocation" name="txtLocation" value="">
<input type="hidden" id="txtElement" name="txtElement" value="123E">
<input type="hidden" id="txtAction" name="txtAction" >
<input id="ReportIdMG" type="hidden" name="ReportIdMG" runat="server">
<iframe id=iFrameTree style="visibility: hidden" frameborder=0></iframe>

<script type="text/javascript">
<%= locationTree %><%= timeTree %><%= elementTree %><%= elementFormTree %>
setupAllTabs();
<%= locationGroup %><%= timeGroup %><%= elementGroup %> 

<%= addCriterias %>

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
//document.onmousemove = get_mouse;

function popup(msg) {
//var content="<table width=250 border='1px' bordercolor=black cellpadding=2 cellspacing=0 bgcolor=#FFFF99><td>" + msg + "</font></td></table>";
//document.getElementById("definition").innerHTML = content;
//skn.display = ''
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

function removeAllCriteria(criteriaGroup){
	//alert(criteriaGroup.varName);
	//alert(criteriaGroup.criterias.length);
	
	if (criteriaGroup.criterias == null) return;
	criteriaGroup.criterias.length = 0;
	criteriaGroup.draw();
	//alert(document.getElementById("imgElement").src);
	document.getElementById("imgElement").src = "../images/buttonUnCheck.gif";

    //refreshProgramYearList();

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

	<%= update366Atime%>
    

    <%= updatePIDBtime%>

</script>

    </form>
	
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
