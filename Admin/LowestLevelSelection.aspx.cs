using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;

using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;

namespace Ndb8.Web.Ndb 
{
	/// <summary>
	/// Summary description for GetReportCriteria.
	/// </summary>
	public partial class LowestLevelSelection : NdbPageBase 
	{
		protected System.Web.UI.WebControls.Button ButtonReport;

		protected string locationTab, locationTree, locationGroup, locationHead;
		protected string timeTab, timeTree, timeGroup, timeHead;
		protected string elementTab, elementTree, elementFormTree, elementGroup, elementHead;
		protected string programTab, programTree, programGroup;

		HttpContext context = HttpContext.Current;

		private const string CACHE_LOCATIONTREE = "locationTree";
		private const string CACHE_TIMETREE = "timeTree";
		private const string CACHE_ELEMENTTREE = "lowestElementTree";

		private const string TREE_TARGET_TIME = "timeGroup";
		private const string TREE_TARGET_LOCATION = "locationGroup";
		private const string TREE_TARGET_ELEMENT = "elementGroup";


		Lookup ui = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e) 
		{

			if (IsSignIn) 
			{

				if (IsPostBack) 
				{

					Session["TimeIn"] = Request.Form["txtTime"].ToString();
					Session["LocationIn"] = Request.Form["txtLocation"].ToString();
                    if (Request.Form["txtElement"].ToString().Contains("'"))
                        Session["ElementList"] = "";
                    else
                        Session["ElementList"] = Request.Form["txtElement"].ToString();


					Session["LowestLevelSQL"]=null;
					Session["lowestLevelDataSet"] = null;
					
					Response.Redirect("LowestLevelUpdate.aspx?db=" + ((Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper()) );

				} 
				else 
				{
					string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
					
					//TabMenu.Title = "Lowest Level Update";//	TabMenu.Title = report.Description;
					//Header.Title = Header.Title + ": " + "Lowest Level Update"; // report.Description;
					//Header.Title = "Test: " + "Lowest Level Update"; 

					int cutoff = Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : ui.GetNdbCutOffTime(databaseName);
					/*
					 * 05/23/2005
					 * At Nadine Nichols' request, allow users to select up to the current
					 * fiscal month instead of the cutoff month for the Analysis database 
					 * (which is two months prior to the current month).
					 */
					int year = Convert.ToInt32(cutoff.ToString().Substring(0, 4));
					int month = Convert.ToInt32(cutoff.ToString().Substring(4, 2));
					switch (month)
					{
						case 11:	cutoff = ((year+1) * 100) + 1;
									break;
						case 12:	cutoff = ((year+1) * 100) + 2;
									break;
						default:	cutoff = (year * 100) + month + 2;
									break;
					}


					string head1 = "<table cellspacing=0 cellpadding=0 width=100% bgcolor=#6699cc border=0><tr><td><img height=20 alt='left curve' src='../images/left_curve.gif' width=10></td><td align=middle><div class=clsReportCriteriaHead align=center>";
					string head2 = "</div></td><td align=right><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
					string head2a = "</div></td><td align=right ><a href=\"javascript:removeAllCriteria(";//<img bgcolor=#6699cc src='../images/buttonDelete.gif' border=0 width=11><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
					string head2b = ");\" title = 'Delete All Selected Elements'><img  src='../images/buttonDelete2.gif' border=0 valign='middle' width=11></a><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
					string head3 = "<table cellspacing=0 cellpadding=1 width=100% bgcolor=#6699cc border=0><tr><td valign=center align=middle><div id='";
					string head4 = "'></div></td></tr></table><br>";

					locationTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgLocation' src='../images/buttonUncheck.gif' border=0>Location</h2><div id=\"treeLocation\"></div></div>";
					locationTree = GetLocationTree("A");
					locationHead = head1 + "1 Location"  + head2 + head3 + "tableLocation" + head4;
					locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', 1,1);" ;


					timeTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgTime' src='../images/buttonUncheck.gif' border=0>Time</h2><div id=\"treeTime\"></div></div>";
					timeTree = GetTimeTree("M", cutoff); 
					timeHead = head1  + "1 - 6 Time(s)"  + head2 + head3 + "tableTime" + head4;
					timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', 1,6 , true);";

					elementTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgElement' src='../images/buttonUncheck.gif' border=0>Element</h2><div id=\"treeLowestElement\"></div></div>";
					elementTree = GetElementTree();
					//elementHead = head1 + "1-10 Element(s)"  + head2 + head3 + "tableElement" + head4;
					elementHead = head1 + "1-10 Element(s)"+ head2a +"elementGroup" + head2b+ head3 + "tableElement" + head4;
					elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup',1,10);";
				}
			}
		}


		private string GetLocationTree(string locationType) 
		{
			string cacheName = CACHE_LOCATIONTREE + locationType;
			if (context.Cache[cacheName] == null) 
			{
				
				StringBuilder s = new StringBuilder();

				s.Append("l0 = new node(\"US\",");
				s.Append("1,"); //folderType
				s.Append("1,"); //Open Or Closed
				s.Append((locationType.IndexOf("U") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
				s.Append("\"0\");\n");

				if (locationType.IndexOf("R") >= 0 || locationType.IndexOf("S") >= 0 || locationType.IndexOf("A") >= 0) 
				{
					DataSet ds = ui.GetLocation();
					DataTable dt = ds.Tables[0];
					foreach (DataRow dr in dt.Rows) 
					{

						if (dr["Id"].ToString() != "0") 
						{
							if (dr["LocationType"].ToString() == "R") 
							{
								s.Append("lR" + dr["Id"].ToString().Replace("-", "_") + " = l" + dr["ParentId"] + ".appendNode(new node(\"" + dr["Description"] + "\",");
								s.Append((locationType.IndexOf("S") < 0 && locationType.IndexOf("A") < 0) ? "4," : "2,");
								s.Append("0,");
								s.Append((locationType.IndexOf("R") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
								s.Append("\"" + dr["Id"] + "\"));\n");
								//s.Append("\"R" + dr["Id"].ToString().Replace("-", "_") + "\"));\n");
							} 
							else 
							{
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


		private string GetTimeTree(string timeType, int cutoff) 
		{

			string cacheName = CACHE_TIMETREE + timeType + cutoff;
			string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
	
			if (context.Cache[cacheName] == null) 
			{
				StringBuilder s = new StringBuilder();
				s.Append("t0 = new node(\"Time\", 1, 1);\n");
				s.Append(getTimeTreeNode(198810, cutoff, timeType, true));
				s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
				context.Cache[cacheName] = s.ToString();
			}
			return (string)context.Cache[cacheName];
		}


		private string getTimeTreeNode(int start, int end, string timeType, bool startAppend)
		{
			int startMonth = start % 100;
			int startMonthOfQuarter = ((startMonth % 3) == 0) ? 3 : (startMonth % 3);
			int startMonthOfYear = (startMonth > 9) ? (startMonth - 9) : (startMonth + 3);
			int startQuarter = (startMonth > 9) ? 1 : ((startMonth + 5) / 3);
			int startYear = (start / 100) + ((startMonth > 9) ? 1 : 0);

			int endMonth = end % 100;
			int endMonthOfQuarter = ((endMonth % 3) == 0) ? 3 : (endMonth % 3);
			int endMonthOfYear = (endMonth > 9) ? (endMonth - 9) : (endMonth + 3);
			int endQuarter = (endMonth > 9) ? 1 : ((endMonth + 5) / 3);
			int endYear = (end / 100) + ((endMonth > 9) ? 1 : 0);

			StringBuilder s = new StringBuilder();
			

			for (int year = endYear; year >= startYear; year--) 
			{
				
				if (!startAppend)
					startAppend = (timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? (year > startYear):false;

				if ( startAppend)
				{
					s.Append("t" + year.ToString() + " = t0.appendNode(new node(\"" + year.ToString() + "\",");
					s.Append((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? "4," : "2,");
					s.Append("0,"); 
					s.Append((timeType.IndexOf("Y") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
					s.Append("\"" + year.ToString() + "\"));\n");
				}
	

				if (timeType.IndexOf("Q") >= 0) 
				{
					for (int quarter =((year==startYear)?startQuarter:1); quarter <= 4; quarter++) 
					{
						if (year == endYear && quarter > endQuarter) break;
						if (!startAppend)
							startAppend = (year==startYear && quarter==startQuarter) ? false:true;

						if ( startAppend)
						{
							s.Append("t" + year.ToString() + "Q" + quarter.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q" + quarter.ToString() + "\",");
							s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
							s.Append("0,");
							s.Append((timeType.IndexOf("Q") > 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
							s.Append("\"" + year.ToString() + "Q" + quarter.ToString() + "\"));\n");
						}

						if (timeType.IndexOf("M") >= 0) 
						{
							for (int month = ((year==startYear && quarter==startQuarter)?startMonthOfQuarter:1); month <= 3; month++) 
							{
								if ((year == endYear) && (quarter == endQuarter) &&  (month > endMonthOfQuarter)) break;
								if (!startAppend)
									startAppend = (year==startYear && quarter==startQuarter && month==startMonthOfQuarter) ? false:true;

								if ( startAppend)
								{
									DateTime dt = GetCalendarDateTime(year, quarter, month);
									s.Append("t" + year.ToString() + "Q" + quarter.ToString() + month.ToString() + " = t" + year.ToString() + "Q" + quarter.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
									s.Append("4,");
									s.Append("1,");
									s.Append("\"" + TREE_TARGET_TIME + "\",");
									s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
								}
							}
						}
					}
				} 
				else if (timeType.IndexOf("M") >= 0) 
				{
					for (int month = ((year==startYear)?startMonthOfYear:1); month <= 12; month++) 
					{
						if ((year == endYear) && (month > endMonthOfYear)) break;
						if (!startAppend)
							startAppend = (year==startYear && month==startMonthOfYear) ? false:true;
						if ( startAppend)
						{
							DateTime dt = GetCalendarDateTime(year, month);
							s.Append("t" + year.ToString() + month.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
							s.Append("4,");
							s.Append("1,");
							s.Append("\"" + TREE_TARGET_TIME + "\",");
							s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
						}
					}
				}
			}

			return s.ToString();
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

		private string GetElementTree() 
		{
			string cacheName = CACHE_ELEMENTTREE;
			//if (context.Cache[cacheName] == null) {
				
			StringBuilder s = new StringBuilder();
			s.Append("e0 = new node(\"Element\", 1, 1);\n");

			//string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
			DataSet ds = ui.GetElement("preload");
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) 
			{
				s.Append("e" + dr["ElementId"].ToString() + " = e0.appendNode(new node(\"" + dr["Description"] + "\",");
				s.Append("2,");
				s.Append("0,");
				//s.Append("\"" + TREE_TARGET_ELEMENT + "\",");
				s.Append("\"\",");
				s.Append("\"" + dr["ElementId"] + "\"));\n");
			}
			s.Append("var treeElement = null; var treeLowestElement = new treeView(); treeLowestElement.topNode = e0; treeLowestElement.div = \"treeLowestElement\"; treeLowestElement.target = \"tableElement\"; treeLowestElement.drawTree();");
			context.Cache[cacheName] = s.ToString();

			//	}
			return (string)context.Cache[cacheName];
		}


		private DateTime GetCalendarDateTime(int fiscalYear, int fiscalQuarter, int monthOfQuarter) 
		{
			int year, month;
			if (fiscalQuarter == 1) 
			{
				year = fiscalYear - 1;
				month = monthOfQuarter + 9;
			} 
			else 
			{
				year = fiscalYear;
				month = ((fiscalQuarter - 2) * 3) + monthOfQuarter;
			}
			return new DateTime(year, month, 1);
		}

		private DateTime GetCalendarDateTime(int fiscalYear, int monthOfYear) 
		{
			int year, month;
			if (monthOfYear < 4) 
			{
				year = fiscalYear - 1;
				month = monthOfYear + 9;
			} 
			else 
			{
				year = fiscalYear;
				month = monthOfYear - 3;
			}
			return new DateTime(year, month, 1);
		}


	}
}
