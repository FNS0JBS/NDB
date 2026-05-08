using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Text;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using Ndb8.Business;
using Ndb8.Common;
using Ndb8.Web;

namespace Ndb8.Web.Admin {

	public partial class GetBudgetCriteria : PageBase {
		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;

		protected string locationTab, locationTree, locationGroup, locationHead;
		protected string timeTab, timeTree, timeGroup, timeHead;
		protected string elementTab, elementTree, elementFormTree, elementGroup, elementHead;
		protected NdbReportSpecification report;

		private const string CACHE_LOCATIONTREE = "locationTree";
		private const string CACHE_TIMETREE = "timeTree";
		private const string CACHE_ELEMENTTREE = "elementTree";
		private const string CACHE_ELEMENTTREE_PROGRAM = "elementTreeProgram";
		private const string CACHE_ELEMENTTREE_FORM = "elementTreeForm";

		private const string TREE_TARGET_TIME = "timeGroup";
		private const string TREE_TARGET_LOCATION = "locationGroup";
		private const string TREE_TARGET_ELEMENT = "elementGroup";
		private const string TREE_TARGET_PROGRAM = "programGroup";

		HttpContext context = HttpContext.Current;

		protected System.Web.UI.HtmlControls.HtmlInputButton GetData;

		Lookup ui = new Lookup();
		protected int timeCount;
		protected string timeList, topNode;
		
		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) {
				
				if (IsPostBack) {
					timeCount = Convert.ToInt32(ddlFromTime.SelectedItem.Value);
					getTimeList();

					Session["TimeIn"] = timeList;
					Session["ElementIn"] = Request.Form["txtElement"].ToString();
					Session["ElementDescIn"] = Request.Form["txtElementDesc"].ToString();
					string loc=Request.Form["txtLocation"].ToString();

					//-----------------------------------------
					//CER 1475, get the pure locationid value, 
					//and remove programid from it if there is any

					if ((Request.QueryString["r"] == "CSFPCSLD") || 
						(Request.QueryString["r"] == "CSFPSUPCSL") ||
						(Request.QueryString["r"] == "CLAD"))
					{
						loc = PurifiedLocationID(loc);
						//CER 1487
						lblFromTime.Visible = false;
						ddlFromTime.Visible = false;
					}

					//-----------------------------------------

					Session["LocationIn"] = (loc == "") ? ui.GetLocationId(Request.Form["txtElement"].ToString().TrimEnd(',')) : loc.TrimEnd(',');

//					Session["LocationIn"] = (Request.Form["txtLocation"].ToString() == "") ? ui.GetLocationId(Request.Form["txtElement"].ToString().TrimEnd(',')) : Request.Form["txtLocation"].ToString();

					if ((Request.QueryString["r"] == "BLS") || 
						(Request.QueryString["r"] == "CDAS") || 
						(Request.QueryString["r"] == "CDQU") || 
						(Request.QueryString["r"] == "CDAU") || 
						(Request.QueryString["r"] == "FSAC") || 
						(Request.QueryString["r"] == "WICOC") || 
						(Request.QueryString["r"] == "CSFPCSLD") || 
						(Request.QueryString["r"] == "CSFPSUPCSL") ||
						(Request.QueryString["r"] == "CLAD"))
					{
						Response.Redirect("UpdateBudget.aspx?db=internal&r="+Request.QueryString["r"]+"&status=");
					} else {
						Response.Redirect("UpdateBudgetYear.aspx?db=internal&r="+Request.QueryString["r"]+"&status=");
					}
				} else {
					string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
					string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
					
					report = ui.GetNdbReport(reportId);

					if (report != null) {
						//TabMenu.Title = report.Description;
						Header.Title = TabMenu.Title + ": " + report.Description;
						//Session["ReportDescription"] = report.Description;
						Session["TimeList"] = report.TimeCriteria;
						topNode = report.ElementList;

						int cutoff;
						if ((reportId.ToUpper() == "CSFPCSLD") ||
							(reportId.ToUpper() == "CSFPSUPCSL"))
						{
							/*
							 * For Caseload screen, show date range up to
							 * the end (September) of current fiscal year
							 */
							if (DateTimeConversion.UTCConversion.ConvertUTCToEST().Month < 10)
								cutoff = DateTimeConversion.UTCConversion.ConvertUTCToEST().Year*100 + 9;							
							else
								cutoff = DateTimeConversion.UTCConversion.ConvertUTCToEST().AddYears(1).Year*100 + 9;
						}
						else
							cutoff = Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : ui.GetNdbCutOffTime(databaseName);

						string head1 = "<table cellspacing=0 cellpadding=0 width=100% bgcolor=#6699cc border=0><tr><td><img height=20 alt='left curve' src='../images/left_curve.gif' width=10></td><td align=middle><div class=clsReportCriteriaHead align=center>";
						string head2 = "</div></td><td align=right><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
						string head2a = "</div></td><td align=right ><a href=\"javascript:removeAllCriteria(";//<img bgcolor=#6699cc src='../images/buttonDelete.gif' border=0 width=11><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
						string head2b = ");\" title = 'Delete All Selected Elements'><img  src='../images/buttonDelete2.gif' border=0 valign='middle' width=11></a><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
						string head3 = "<table cellspacing=0 cellpadding=1 width=100% bgcolor=#6699cc border=0><tr><td valign=center align=middle><div id='";
						string head4 = "'></div></td></tr></table><br>";

						if (report.MinLocation > 0) {
							locationTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgLocation' src='../images/buttonUncheck.gif' border=0>Location</h2><div id=\"treeLocation\"></div></div>";
							if (reportId.ToUpper() == "CSFPCSLD")
								locationTree = GetCSFPCaseloadLocationTree();
							else if (reportId.ToUpper() == "CSFPSUPCSL")
								locationTree = GetCSFPSUPCaseloadLocationTree();
							else
								locationTree = GetLocationTree(report.LocationCriteria);
							locationHead = head1 + report.MinLocation + ((report.MaxLocation > report.MinLocation) ? " - " + report.MaxLocation : "") + " Location" + ((report.MaxLocation > 1) ? "s" : "") + head2 + head3 + "tableLocation" + head4;
							}

						if (report.MinTime > 0) {
							timeTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgTime' src='../images/buttonUncheck.gif' border=0>Time</h2><div id=\"treeTime\"></div></div>";
							timeTree = GetTimeTree(report.TimeCriteria, cutoff, reportId); 
							timeHead = head1 + report.MinTime + ((report.MaxTime > report.MinTime) ? " - " + report.MaxTime : "") + " Time" + ((report.MaxTime > 1) ? "s" : "") + head2 + head3 + "tableTime" + head4;
							}

						if (report.MinElement > 0) {
							elementTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgElement' src='../images/buttonUncheck.gif' border=0>Element</h2><div id=\"treeElement\"></div><div id=\"treeElementForm\"></div></div>";
							elementTree = GetElementTree();
							//elementHead = head1 + report.MinElement + ((report.MaxElement > report.MinElement) ? " - " + report.MaxElement : "") + " Element" + ((report.MaxElement > 1) ? "s" : "") + head2 + head3 + "tableElement" + head4;
							elementHead = head1 + report.MinElement + ((report.MaxElement > report.MinElement) ? " - " + report.MaxElement : "") + " Element" + ((report.MaxElement > 1) ? "s" : "") + head2a +"elementGroup" + head2b+ head3 + "tableElement" + head4;
						}

						locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', " + report.MinLocation + "," + report.MaxLocation + ");";
						timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', " + report.MinTime + "," + report.MaxTime + ", true);";
						elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', " + report.MinElement + "," + report.MaxElement + ");";

						for (int i = 0; i < 12; i++) {
							ddlFromTime.Items.Add((i+1).ToString());
						}

						ddlFromTime.SelectedIndex = 0;
						if (reportId == "RAP" ||reportId == "FSBG" || reportId == "FSOC" || reportId == "CNOC" || reportId == "FDPIROC" || reportId == "FDOC" || reportId == "CSFPOC" || reportId == "CSFPSUPOC") {
							lblFromTime.Visible = false;
							ddlFromTime.Visible = false;
						}

						//CER 1487
						if ((Request.QueryString["r"] == "CSFPCSLD") || 
							(Request.QueryString["r"] == "CSFPSUPCSL") ||
							(Request.QueryString["r"] == "CLAD"))
						{
							lblFromTime.Visible = false;
							ddlFromTime.Visible = false;
						}
					}
				}
			}
		}

		#region Web Form Designer generated code
		override protected void OnInit(EventArgs e)
		{
			//
			// CODEGEN: This call is required by the ASP.NET Web Form Designer.
			//
			InitializeComponent();
			base.OnInit(e);
		}
		
		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent()
		{    

		}
		#endregion

		private void getTimeList() {
			int[] TimeID = new int[timeCount];
			if (Session["TimeList"].ToString() == "Y") {
				for (int i=0; i<timeCount; i++){
					TimeID[i] = (Convert.ToInt32(Request.Form["txtTime"].ToString().TrimEnd(','))-i)*100+9;
					if (TimeID[i] >198809){
						timeList = timeList + TimeID[i] + ",";
					}
				}
			}
			else if (Session["TimeList"].ToString() == "Q"){
				int month = 0;
				int year = 0;
				switch (Request.Form["txtTime"].ToString().TrimEnd(',').Substring(4,2)) {
					case "Q1":
						month = 12;
						break;
					case "Q2":
						month = 3;
						break;
					case "Q3":
						month = 6;
						break;
					case "Q4":
						month = 9;
						break;

				};
				if (month == 12){ 
					year = Convert.ToInt32(Request.Form["txtTime"].ToString().TrimEnd(',').Substring(0,4)) - 1;
				}
				else {
					year = Convert.ToInt32(Request.Form["txtTime"].ToString().TrimEnd(',').Substring(0,4));
				}

				for (int i=0; i<timeCount; i++){
					if ((year*12+month-3*i)%12==0){
						TimeID[i] = ((year*12+month-3*i)/12-1)*100 + 12;
					}
					else {
						TimeID[i] = ((year*12+month-3*i)/12)*100 + (year*12+month-3*i)%12;
					}
					if (TimeID[i] >198809){
						timeList = timeList + TimeID[i] + ",";
					}
				}
			}
			else {
				for (int i=0; i<timeCount; i++){
					if (Convert.ToInt32(Request.Form["txtTime"].ToString().TrimEnd(','))%100 > i){
						TimeID[i] = Convert.ToInt32(Request.Form["txtTime"].ToString().TrimEnd(','))-i;
					}
					else {
						TimeID[i] = Convert.ToInt32(Request.Form["txtTime"].ToString().TrimEnd(','))-i-88;
					}
					if (TimeID[i] >198809){
						timeList = timeList + TimeID[i] + ",";
					}
				} 
			}
		}

		private string GetLocationTree(string locationType) {
			string cacheName = CACHE_LOCATIONTREE + locationType;
			if (context.Cache[cacheName] == null) {
				
				StringBuilder s = new StringBuilder();

				s.Append("l0 = new node(\"US\",");
				s.Append("1,"); //folderType
				s.Append("1,"); //Open Or Closed
				s.Append((locationType.IndexOf("U") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
				s.Append("\"0\");\n");

				if (locationType.IndexOf("R") >= 0 || locationType.IndexOf("S") >= 0 || locationType.IndexOf("A") >= 0) {
					DataSet ds = ui.GetLocation();
					DataTable dt = ds.Tables[0];
					foreach (DataRow dr in dt.Rows) {

						if (dr["Id"].ToString() != "0") {
							if (dr["LocationType"].ToString() == "R") {
								s.Append("lR" + dr["Id"].ToString().Replace("-", "_") + " = l" + dr["ParentId"] + ".appendNode(new node(\"" + dr["Description"] + "\",");
								s.Append((locationType.IndexOf("S") < 0 && locationType.IndexOf("A") < 0) ? "4," : "2,");
								s.Append("0,");
								s.Append((locationType.IndexOf("R") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
								s.Append("\"" + dr["Id"] + "\"));\n");
							} else {
								s.Append("l" + dr["Id"] + " = lR" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + dr["Description"] + "\",");
								s.Append(locationType.IndexOf("A") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((locationType.IndexOf("S") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
								s.Append("\"" + dr["Id"] + "\"));\n");
							}
						}
					}
				}
				s.Append("var treeLocation = new treeView(); treeLocation.topNode = l0; treeLocation.div = \"treeLocation\"; treeLocation.target = \"tableLocation\"; treeLocation.drawTree();");
				context.Cache[cacheName] = s.ToString();
			}
			return (string)context.Cache[cacheName];
		}


		private string GetCSFPCaseloadLocationTree() 
		{
			string cacheName = CACHE_LOCATIONTREE + "CSFPCaseload";
			if (context.Cache[cacheName] == null) 
			{
				
				StringBuilder s = new StringBuilder();

				s.Append("l0 = new node(\"US\",");
				s.Append("1,"); //folderType
				s.Append("1,"); //Open Or Closed
				//s.Append((locationType.IndexOf("U") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
//				s.Append("null,"); //Url, CER 1475 comment out

				//Add url for US, CER 1475
				s.Append("\"" + TREE_TARGET_LOCATION + "\",");	//CER 1475

				s.Append("\"0\");\n");

				DataSet ds = ui.GetCSFPCaseloadLocation();
				DataTable dt = ds.Tables[0];
				foreach (DataRow dr in dt.Rows) 
				{

					if (dr["Id"].ToString() != "0") 
					{
						if (dr["LocationType"].ToString() == "R") 
						{
							s.Append("lR" + dr["Id"].ToString().Replace("-", "_") + " = l" + dr["ParentId"] + ".appendNode(new node(\"" + dr["Description"] + "\",");
							//s.Append((locationType.IndexOf("S") < 0 && locationType.IndexOf("A") < 0) ? "4," : "2,");
							s.Append("2,");
							s.Append("0,");
							//s.Append((locationType.IndexOf("R") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
							//open for region URL, CER 1475
							s.Append("\"" + TREE_TARGET_LOCATION + "\","); //Url	//CER 1475
//							s.Append("null,"); //Url	//comment out by CER 1475
							s.Append("\"" + dr["Id"] + "\"));\n");
						} 
						else 
						{
							s.Append("l" + dr["Id"] + " = lR" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + dr["Description"] + "\",");
							//s.Append(locationType.IndexOf("A") < 0 ? "4," : "2,");
							s.Append("2,");
							s.Append("0,");
							//s.Append((locationType.IndexOf("S") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
							//open for state URL, CER 1475
							s.Append("\"" + TREE_TARGET_LOCATION + "\","); //Url	//CER 1475
//							s.Append("null,"); //Url	//comment out by CER 1475
							s.Append("\"" + dr["Id"] + "\"));\n");
						}
					}
				}

				s.Append("var treeLocation = new treeView(); treeLocation.topNode = l0; treeLocation.div = \"treeLocation\"; treeLocation.target = \"tableLocation\"; treeLocation.drawTree();");
				context.Cache[cacheName] = s.ToString();
			}
			return (string)context.Cache[cacheName];
		}

		private string GetCSFPSUPCaseloadLocationTree() 
		{
			string cacheName = CACHE_LOCATIONTREE + "CSFPSUPCaseload";
			if (context.Cache[cacheName] == null) 
			{
				
				StringBuilder s = new StringBuilder();

				s.Append("l0 = new node(\"US\",");
				s.Append("1,"); //folderType
				s.Append("1,"); //Open Or Closed
				//s.Append((locationType.IndexOf("U") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
//				s.Append("null,"); //Url

				//Add url for US, CER 1475
				s.Append("\"" + TREE_TARGET_LOCATION + "\",");	//CER 1475

				s.Append("\"0\");\n");

				DataSet ds = ui.GetCSFPSUPCaseloadLocation();
				DataTable dt = ds.Tables[0];
				foreach (DataRow dr in dt.Rows) 
				{

					if (dr["Id"].ToString() != "0") 
					{
						if (dr["LocationType"].ToString() == "R") 
						{
							s.Append("lR" + dr["Id"].ToString().Replace("-", "_") + " = l" + dr["ParentId"] + ".appendNode(new node(\"" + dr["Description"] + "\",");
							//s.Append((locationType.IndexOf("S") < 0 && locationType.IndexOf("A") < 0) ? "4," : "2,");
							s.Append("2,");
							s.Append("0,");
							//s.Append((locationType.IndexOf("R") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
							//open for region URL, CER 1475
							s.Append("\"" + TREE_TARGET_LOCATION + "\","); //Url	//CER 1475
//							s.Append("null,"); //Url	//comment out by CER 1475
							s.Append("\"" + dr["Id"] + "\"));\n");
						} 
						else 
						{
							s.Append("l" + dr["Id"] + " = lR" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + dr["Description"] + "\",");
							//s.Append(locationType.IndexOf("A") < 0 ? "4," : "2,");
							s.Append("2,");
							s.Append("0,");
							//s.Append((locationType.IndexOf("S") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
							//open for state URL, CER 1475	
							s.Append("\"" + TREE_TARGET_LOCATION + "\","); //Url	//CER 1475
//							s.Append("null,"); //Url	//comment out by CER 1475
							s.Append("\"" + dr["Id"] + "\"));\n");
						}
					}
				}

				s.Append("var treeLocation = new treeView(); treeLocation.topNode = l0; treeLocation.div = \"treeLocation\"; treeLocation.target = \"tableLocation\"; treeLocation.drawTree();");
				context.Cache[cacheName] = s.ToString();
			}
			return (string)context.Cache[cacheName];
		}
		

		private string GetTimeTree(string timeType, int cutoff, string reportId) 
		{
			string cacheName = CACHE_TIMETREE + timeType + cutoff;
			int cutoffMonth = cutoff % 100;
			int cutoffMonthOfQuarter = ((cutoffMonth % 3) == 0) ? 3 : (cutoffMonth % 3);
			int cutoffMonthOfYear = (cutoffMonth > 9) ? (cutoffMonth - 9) : (cutoffMonth + 3);
			int cutoffQuarter = (cutoffMonth > 9) ? 1 : ((cutoffMonth + 5) / 3);
			int cutoffYear = (cutoff / 100) + ((cutoffMonth > 9) ? 1 : 0);

			int startYear;
			if (reportId == "CSFPSUPCSL")
				startYear = 2006;
			else if (reportId == "RAP")
				startYear = 2009;
			else
				startYear = 1989;

			StringBuilder s = new StringBuilder();
			s.Append("t0 = new node(\"Time\", 1, 1);\n");
			for (int year = cutoffYear; year >= startYear; year--) {
				s.Append("t" + year.ToString() + " = t0.appendNode(new node(\"" + year.ToString() + "\",");
				s.Append((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? "4," : "2,");
				s.Append("0,"); 
				s.Append((timeType.IndexOf("Y") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
				s.Append("\"" + year.ToString() + "\"));\n");

				if (timeType.IndexOf("Q") >= 0) {
					for (int quarter = 1; quarter <= 4; quarter++) {
						if (year == cutoffYear && quarter > cutoffQuarter) break;
						s.Append("t" + year.ToString() + "Q" + quarter.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q" + quarter.ToString() + "\",");
						s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
						s.Append("0,");
						s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
						s.Append("\"" + year.ToString() + "Q" + quarter.ToString() + "\"));\n");

						if (timeType.IndexOf("M") >= 0) {
							for (int month = 1; month <= 3; month++) {
								if ((year == cutoffYear) && (quarter == cutoffQuarter) &&  (month > cutoffMonthOfQuarter)) break;
								DateTime dt = GetCalendarDateTime(year, quarter, month);
								s.Append("t" + year.ToString() + month.ToString() + " = t" + year.ToString() + "Q" + quarter.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
								s.Append("4,");
								s.Append("1,");
								s.Append("\"" + TREE_TARGET_TIME + "\",");
								s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
							}
						}
					}
				} else if (timeType.IndexOf("M") >= 0) {
					for (int month = 1; month <= 12; month++) {
						if ((year == cutoffYear) && (month > cutoffMonthOfYear)) break;
						DateTime dt = GetCalendarDateTime(year, month);
						s.Append("t" + year.ToString() + month.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
						s.Append("4,");
						s.Append("1,");
						s.Append("\"" + TREE_TARGET_TIME + "\",");
						s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
					}
				}
			}
			s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
			context.Cache[cacheName] = s.ToString();

			return (string)context.Cache[cacheName];
		}

		private DateTime GetCalendarDateTime(int fiscalYear, int fiscalQuarter, int monthOfQuarter) {
			int year, month;
			if (fiscalQuarter == 1) {
				year = fiscalYear - 1;
				month = monthOfQuarter + 9;
			} else {
				year = fiscalYear;
				month = ((fiscalQuarter - 2) * 3) + monthOfQuarter;
			}
			return new DateTime(year, month, 1);
		}

		private DateTime GetCalendarDateTime(int fiscalYear, int monthOfYear) {
			int year, month;
			if (monthOfYear < 4) {
				year = fiscalYear - 1;
				month = monthOfYear + 9;
			} else {
				year = fiscalYear;
				month = monthOfYear - 3;
			}
			return new DateTime(year, month, 1);
		}


		private string GetElementTree() {
			string cacheName = CACHE_ELEMENTTREE_PROGRAM;
				
			StringBuilder s = new StringBuilder();
			s.Append("e0 = new node(\"Element\", 1, 1);\n");

			//DataSet ds = ui.GetElement();
			DataSet ds = ui.GetBudgetElement(topNode);
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) {
				s.Append("e" + dr["ElementId"].ToString() + " = e0.appendNode(new node(\"" + dr["Description"] + "\",");
				s.Append("2,");
				s.Append("0,");
				s.Append("\"\",");
				s.Append("\"" + dr["ElementId"] + "\"));\n");
			}
			s.Append("var treeElement = new treeView(); treeElement.topNode = e0; treeElement.div = \"treeElement\"; treeElement.target = \"tableElement\"; treeElement.drawTree();");
			context.Cache[cacheName] = s.ToString();

			return (string)context.Cache[cacheName];
			//return s.ToString();
		}

		private string GetElementTreeByProgram() {
			string cacheName = CACHE_ELEMENTTREE_PROGRAM;
				
			StringBuilder s = new StringBuilder();
			s.Append("e0 = new node(\"Element\", 1, 1);\n");

			DataSet ds = ui.GetProgramList();
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) {
				s.Append("e" + dr["ProgramId"].ToString().Replace(".", "") + " = e0.appendNode(new node(\"" + dr["Display"] + "\",");
				s.Append("2,");
				s.Append("0,");
				s.Append("\"\",");
				s.Append("\"" + dr["ProgramId"] + "\"));\n");
			}
			s.Append("var treeElement = new treeView(); treeElement.topNode = e0; treeElement.div = \"treeElement\"; treeElement.target = \"tableElement\"; treeElement.drawTree();");
			context.Cache[cacheName] = s.ToString();

			return (string)context.Cache[cacheName];
		}

		private string GetElementTreeByForm() {
			string cacheName = CACHE_ELEMENTTREE_FORM;
				
			StringBuilder s = new StringBuilder();
			s.Append("f0 = new node(\"Element\", 1, 1);\n");

			DataSet ds = ui.GetFormList();
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) {
				s.Append("f" + dr["FormId"].ToString().Replace("-", "") + " = f0.appendNode(new node(\"" + dr["Display"] + "\",");
				s.Append("2,");
				s.Append("0,");
				s.Append("\"\",");
				s.Append("\"F" + dr["FormId"] + "\"));\n");
			}
			s.Append("var treeElementForm = new treeView(); treeElementForm.topNode = f0; treeElementForm.div = \"treeElementForm\"; treeElementForm.target = \"tableElement\"; treeElementForm.drawTree();");
			context.Cache[cacheName] = s.ToString();

			return (string)context.Cache[cacheName];
		}

		//CER 1475, purified the locationid value, try to remove any non-digit chars if there is any
		private string PurifiedLocationID(string location)
		{
			string pureLoc = "";

			location = location.TrimEnd(',');

			for (int i = 0; i < location.Trim().Length; i ++)
			{
				switch (location.Substring(i, 1))
				{
					case "0":
					case "1":
					case "2":
					case "3":
					case "4":
					case "5":
					case "6":
					case "7":
					case "8":
					case "9":
					case "-":
					case ",":
						pureLoc = pureLoc + location.Substring(i, 1);
						break;
				}
			}
			return pureLoc;		
		}
	}
}
