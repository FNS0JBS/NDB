/*
 * Ndb.GetOutputReport
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Ndb/GetOutputReport.aspx.cs 1     6/03/13 2:06p Jshi $
 */

using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;
using Ndb8.Common;
using Ndb8.Business;
using System.Configuration;

namespace Ndb8.Web.Ndb 
{
	/// <summary>
	/// Summary description for GetReportCriteria.
	/// </summary>
	public partial class GetOutputReport: NdbPageBase 
	{

		//protected System.Web.UI.WebControls.TextBox txtTime, txtLocation, txtElement;
		protected System.Web.UI.WebControls.Button ButtonReport;
		protected System.Web.UI.WebControls.Button ButtonSave;

		protected string locationTab, locationTree, locationGroup, locationHead;
		protected string timeTab, timeTree, timeGroup, timeHead;
		protected string elementTab, elementTree, elementFormTree, elementGroup, elementHead;
		protected string projectTab, projectTree, projectGroup, projectHead;
		protected string programTab, programTree, programGroup;
		protected string remarkHead, factorHead, fiscalFYQHead;
		protected string addCriteria, yearSelected;
		protected string ratioHead;
		//protected NdbReportCriteria report;
		protected NdbReportSpecification report;
		protected string disclaimer;

		HttpContext context = HttpContext.Current;

		private const string CACHE_LOCATIONTREE = "locationTree";
		private const string CACHE_LOCATIONTREE_NO_DOD = "locationiTreeNoDoD";
		private const string CACHE_TIMETREE = "timeTree";
		private const string CACHE_ELEMENTTREE = "elementTree";
		private const string CACHE_ELEMENTTREE_PROGRAM = "elementTreeProgram";
		private const string CACHE_ELEMENTTREE_FORM = "elementTreeForm";
		private const string CACHE_PROJECTTREE = "projectTree";

		private const string TREE_TARGET_TIME = "timeGroup";
		private const string TREE_TARGET_LOCATION = "locationGroup";
		private const string TREE_TARGET_ELEMENT = "elementGroup";
		private const string TREE_TARGET_PROGRAM = "programGroup";
		private const string TREE_TARGET_PROJECT = "projectGroup";

		Lookup ui = new Lookup();

        private const string disclaimerMessage = "<div style='align:left; font-size:66%'>*** Note that this report retrieves data directly from the real-time Food Programs and Reporting System (FPRS) database. The results are up to the moment and therefore may be different from other NDB reports. <br/></div>";

        protected void Page_Load(object sender, System.EventArgs e) 
		{
			if (IsSignIn) 
			{
				if ((NdbUser.SystemAdmin) || (NdbUser.Contractor))
					blnAllLocations.Value = "Y";
				else
					blnAllLocations.Value = "N";

				cannedReportId.Value = Request.QueryString["r"].ToUpper();
				//CER1620 Francis add one more parameter to distinguish Word from Excel
				string reportType = (Request.QueryString["t"] == null) ? "" : Request.QueryString["t"];

                //CER 1806

                //				if (cannedReportId.Value == "RISKMANAGE")
                //				{
                //Page.RegisterStartupScript("DueDateUserGuide", "<script type='text/javascript'>window.open('../ndb/pdf/ReportITOEndingInventory.pdf','_blank');</script>");
                //Page.RegisterStartupScript("DueDateUserGuide", "<script type='text/javascript'>document.getElementById('UG').innerHTML='<br/><br/><a href=" + "../ndb/pdf/Due%20Date%20Report%20Instruction.pdf" +" target=_blank>Due Date Report Instruction</a>'</script>");
                //Page.RegisterStartupScript("DueDateUserGuide", "<script type='text/javascript'>document.getElementById('UG').innerHTML='<br/><br/><a href=" + "../ndb/pdf/Due%20Date%20Report%20Instruction.pdf" +" target=_blank>Instruction</a>'</script>");
                //				}
                //

                if (Request.QueryString["r"].ToUpper() == "NPERATE")
                {
                    // CER1620 to add report type
                    //Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
                    Response.Redirect("GetReport.aspx?db=internal&r=" + Request.QueryString["r"] + "&t=" + reportType);

                }
                

                else if (IsPostBack)
                {
                    if(IsSSRSReport(cannedReportId.Value))
                    {
                        string s = "";

                        if (cannedReportId.Value == "ITOINVENT")
                            s = "<script> window.open('" + ConfigurationManager.AppSettings.Get("SSRSITOInventoryReportPath") + "', '_blank') </script>";
                        else if (cannedReportId.Value == "SSRS640A" || cannedReportId.Value == "SSRS640B")
                        {
                            s = "<script> window.open('" + ConfigurationManager.AppSettings.Get("SSRSServer") + ConfigurationManager.AppSettings.Get("SSRSReportPath") + cannedReportId.Value + "', '_blank') </script>";
                        }
                        else if (cannedReportId.Value == "SUBMSTATUS")
                        {
                            disclaimer = disclaimerMessage;
                            ClientScript.RegisterStartupScript(this.GetType(), "submstatus", "<script>openWindowWithPost('" + ConfigurationManager.AppSettings.Get("SubmissionStatusReportPath") + "','UserLocationId','" + NdbUser.UserLocationGroupId.ToString() + "');</script>");
                        }
                        Response.Write(s);

						BuildCriteriaTree();

						return;
					}
                    

                    BuildCriteriaTree();

					Session["TimeIn"] = Request.Form["txtTime"].ToString();
					Session["LocationIn"] = Request.Form["txtLocation"].ToString();
					Session["ElementList"] = Request.Form["txtElement"].ToString();
					Session["ProjectIn"] = Request.Form["txtProject"].ToString();
					Session["SS2RawData"] = "false";

					if (Request.Form["inputRatio"] != null)
						Session["RatioIn"] = Request.Form["inputRatio"].ToString();
					else
						Session["RatioIn"] = "";

					if (Request.Form["inputRemark"] != null)
						Session["RemarkFlag"] = Request.Form["inputRemark"].ToString();
					else 
						Session["RemarkFlag"] = "";

					if (Request.Form["inputAdjustedFactor"] != null)
						Session["AdjustedFactor"] = Request.Form["inputAdjustedFactor"].ToString();
					else
						Session["AdjustedFactor"] = "";

					if (Request.Form["inputInflatedFactor"] != null)
						Session["InflatedFactor"] = Request.Form["inputInflatedFactor"].ToString();
					else
						Session["InflatedFactor"] = "";

					if (Request.Form["selectFiscalYear"] != null)
						Session["FiscalYear"] = Request.Form["selectFiscalYear"].ToString();
					else
						Session["FiscalYear"] = "";

					if (Request.Form["selectQuarter"] != null)
						Session["FiscalQuarter"] = Request.Form["selectQuarter"].ToString();
					else
						Session["FiscalQuarter"] = "";

					//Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
					//					if (Session["ProgramDataReportId"] != null)
					//						Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
					//					else
					//						Response.Redirect("FilterOutputReport.aspx?db=internal&r="+Request.QueryString["r"]);
					string reportId = Request.QueryString["r"];
					if (Session["ProgramDataReportId"] != null)
					{
						string programDataReportId = Session["ProgramDataReportId"].ToString();
						// CER1620 to add report type
						//Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
						Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
						
					}
					else
					{
						if ((reportId == "SNCT013R1") || (reportId == "SNCT014R1"))
						{
							if (Request.Form["blnSNCT013Proceed"] != "true")
							{
								string locationIn = Request.Form["txtLocation"].ToString();
								locationIn = locationIn.Replace("," , "");
								string timeIn = Request.Form["txtTime"].ToString();
								timeIn = timeIn.Replace("," , "");
								Lookup lookup = new Lookup();
								int worksheetCount = lookup.GetSNCT013R1WorksheetCount(locationIn, timeIn);
								if (worksheetCount > 30)
								{
									ExcelWorksheetCount.Value = worksheetCount.ToString();
									minutesToProcess.Value = Convert.ToString(Math.Ceiling(worksheetCount/30.0));
									BuildCriteriaTree();
									string locationId = Request.Form["txtLocation"].ToString().Replace(",", ""); 
									string timeId = Request.Form["txtTime"].ToString().Replace(",", "");
									string locationName = Request.Form["txtLocationDesc"].ToString().Replace(",", "");
									string timeName = Request.Form["txtTimeDesc"].ToString().Replace(",", "");
									addCriteria = "openFile(\"locationGroup\",\"" + locationName + "\",\"" + locationId + "\");" +
										"openFile(\"timeGroup\",\"" + timeName + "\",\"" + timeId + "\");" +
										"document.getElementById(\"txtLocation\").value = " + locationId + ";" +
										"document.getElementById(\"txtTime\").value = " + timeId + ";";
								}
								else
									// CER1620 to add report type
									//Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
									Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
							}
							else
								// CER1620 to add report type
								//Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
								Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
						}
						else if (reportId == "SNAR004R")
						{
							if (Convert.ToInt16(Request.Form["txtTime"].ToString().Substring(0,4)) > 2006)
							{
								reportId = "SNAR004R2";
							}
							else
							{
								reportId = "SNAR004R1";
							}
							// CER1620 to add report type
							//Response.Redirect("FilterOutputReport.aspx?db=internal&r="+reportId);
							Response.Redirect("FilterOutputReport.aspx?db=internal&r="+reportId+"&t="+reportType);
						}
						else 
						{ 
							// CER1620 to add report type
							//Response.Redirect("FilterOutputReport.aspx?db=internal&r="+Request.QueryString["r"]);
							Response.Redirect("FilterOutputReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
						}
					}
				} 
				else 
				{
                    
                    //SSRSReportViewer.Visible = false;
                    BuildCriteriaTree();
                    
                    
					//BuildCriteriaTree();
					//					string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
					//					string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
					//					switch (reportId.ToUpper())
					//					{
					//						case "WICPARTLAT" :
					//						case "WICPARTFY":		TabMenu.TabId = 12;
					//												databaseName = NdbConstant.DB_PRELOAD;
					//												Session["databaseName"] = NdbConstant.DB_PRELOAD;
					//												Header.Title = "Program Data (Preload Database)";
					//												Session["ProgramDataReportId"] = reportId;
					//												break;
					//					}
					//
					//					report = ui.GetNdbReport(reportId);
					//					if (report != null) 
					//					{
					//				
					//						TabMenu.Title = report.Description;
					//						Header.Title = Header.Title +": " +  report.Description;
					//						Header.SubTitle = "<a href=samples/" + report.ReportId  + ".htm target='_blank' class=treeItem>View " + report.Name + " sample</a>";
					//
					//						int cutoff =   GetReportCutOffTime(reportId, databaseName);				
					//						string head1 = "<table cellspacing=0 cellpadding=0 width=100% bgcolor=#6699cc border=0><tr><td><img height=20 alt='left curve' src='../images/left_curve.gif' width=10></td><td align=middle><div class=clsReportCriteriaHead align=center>";
					//						string head2 = "</div></td><td align=right><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
					//						string head3 = "<table cellspacing=0 cellpadding=1 width=100% bgcolor=#6699cc border=0><tr><td valign=center align=middle><div id='";
					//						string head4 = "'></div></td></tr></table><br>";
					//
					//					
					//						if (report.MinLocation > 0) 
					//						{
					//							locationTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgLocation' src='../images/buttonUncheck.gif' border=0>Location</h2><div id=\"treeLocation\"></div></div>";
					//							switch(reportId.ToUpper())
					//							{
					//								case "SNAR081R1":
					//								case "SNAR121R3":
					//								case "SNAR122R3":
					//								case "SNAR133R2":
					//								case "SNAR141R1":
					//								case "SNAR143R1":
					//								case "SNCT002R1":
					//								case "SNCT013R1":
					//								case "SNCT014R1":
					//								case "SNCT022R1":
					//								case "SNCT023R1":
					//								case "SNCT024R1":
					//								case "SNCT025R1":
					//								case "SNCT027R1":
					//								case "SNCT027R2":
					//								case "SNCT027R3":
					//								case "SNCT028R1":
					//								case "SNFA013R4":
					//								case "SNFA015R2":
					//								case "SNFA016R1":	
					//								case "SNFA038LR1":  locationTree = GetLocationTree(report.LocationCriteria, false);
					//													break;
					//								default:			locationTree = GetLocationTree(report.LocationCriteria, true);
					//													break;
					//							}
					//							locationHead = head1 + report.MinLocation + ((report.MaxLocation > report.MinLocation) ? " - " + report.MaxLocation : "") + " Location" + ((report.MaxLocation > 1) ? "s" : "") + head2 + head3 + "tableLocation" + head4;
					//							//locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', " + report.MinLocation + "," + report.MaxLocation + ");";
					//						}
					//
					//						if (report.MinTime > 0) 
					//						{
					//							timeTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgTime' src='../images/buttonUncheck.gif' border=0>Time</h2><div id=\"treeTime\"></div></div>";
					//							timeTree = GetTimeTree(report.TimeCriteria, cutoff); 
					//							timeHead = head1 + report.MinTime + ((report.MaxTime > report.MinTime) ? " - " + report.MaxTime : "") + " Time" + ((report.MaxTime > 1) ? "s" : "") + head2 + head3 + "tableTime" + head4;
					//							//timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', " + report.MinTime + "," + report.MaxTime + ", true);";
					//						}
					//
					//						if (report.MinElement > 0) 
					//						{
					//							elementTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgElement' src='../images/buttonUncheck.gif' border=0>Element</h2><div id=\"treeElement\"></div><div id=\"treeElementForm\"></div></div>";
					//							elementTree = GetElementTree();
					//							//elementTree = GetElementTreeByProgram();
					//							//elementFormTree = GetElementTreeByForm();
					//							elementHead = head1 + report.MinElement + ((report.MaxElement > report.MinElement) ? " - " + report.MaxElement : "") + " Element" + ((report.MaxElement > 1) ? "s" : "") + head2 + head3 + "tableElement" + head4;
					//							//elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', " + report.MinElement + "," + report.MaxElement + ");";
					//						}
					//
					//						if (report.MinProject > 0)
					//						{
					//							projectTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgProject' src='../images/buttonUncheck.gif' border=0>Project</h2><div id=\"treeProject\"></div></div>";
					//							projectTree = GetProjectTree(report.ProjectCriteria);
					//							projectHead = head1 + report.MinProject + ((report.MaxProject > report.MinProject) ? " - " + report.MaxProject : "") + " Project" + ((report.MaxProject > 1) ? "s" : "") + head2 + head3 + "tableProject" + head4;
					//						}
					//						
					//
					//						if (report.ShowPercentage) 
					//						{
					//							ratioHead = head1 + "1 Ratio"  + head2 + head3 + "tableRatio" + "'>";
					//							ratioHead += "<table id=" + "ratioTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
					//							ratioHead += "<tr><td valign=center><ul class=clsReportCriteriaBullet><li type=disc><font style='color: #003399'>" ;
					//							ratioHead += "<Input Type=\"text\", name=\"inputRatio\", size = 2, value=\"30\" onBlur= \"ratioCheck()\" style='font-size:100%'></input>" + "%</font></li></ui></td>";
					//							ratioHead += "<td valign=center width=15%>";
					//							ratioHead += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
					//							ratioHead += "</td></tr></table>" + "</div></td></tr></table>";
					//						}
					//
					//						if (report.Name == "FSFA001R1") {
					//							remarkHead = head1 + "Remark"  + head2 + head3 + "tableRemark" + "'>";
					//							remarkHead += "<table id=" + "remarkTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
					//							remarkHead += "<tr><td valign=center><font style='color: #003399'>" ;
					//							remarkHead += "<Input Type=\"checkbox\", id=\"inputRemark\", name=\"inputRemark\"></input>" + "Remark Only</font></td>";
					//							remarkHead += "<td valign=center width=15%>";
					//							remarkHead += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
					//							remarkHead += "</td></tr></table>" + "</div></td></tr></table>";
					//						}
					//
					//						if (report.Name == "SNAR133R2") 
					//						{
					//							factorHead = head1 + "Factor"  + head2 + head3 + "tableFactor" + "'>";
					//							factorHead += "<table id=" + "factorTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
					////							factorHead += "<tr><td valign=center><font style='color: #003399'>" ;
					////							factorHead += "&nbsp;Adjusted Factor:&nbsp;&nbsp;<Input Type=\"textbox\", id=\"inputAdjustedFactor\", name=\"inputAdjustedFactor\"></input><br>";
					////							factorHead += "&nbsp;Inflated Factor:&nbsp;&nbsp;&nbsp;<Input Type=\"textbox\", id=\"inputInflatedFactor\", name=\"inputInflatedFactor\"></input></font></td>";
					////							factorHead += "<td valign=center width=15%>";
					////							factorHead += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
					////							factorHead += "</td></tr></table>" + "</div></td></tr></table>";
					//							factorHead += "<font style='color: #003399'>";
					//							factorHead += "<tr>";
					//							factorHead += "<td width=108px>&nbsp;Adjusted Factor:</td>" ;
					//							factorHead += "<td><Input Type=\"text\", id=\"inputAdjustedFactor\", name=\"inputAdjustedFactor\" size=8></input></td>";
					//							factorHead += "</tr>";
					//							factorHead += "<tr>";
					//							factorHead += "<td>&nbsp;Inflated Factor:</td>" ;
					//							factorHead += "<td><Input Type=\"text\", id=\"inputInflatedFactor\", name=\"inputInflatedFactor\" size=8></input></td>";
					//							factorHead += "</tr>";
					//							factorHead += "</table>" + "</div></td></tr></table>";
					//						}
					//
					//						locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', " + report.MinLocation + "," + report.MaxLocation + ");";
					//						timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', " + report.MinTime + "," + report.MaxTime + ", true);";
					//						elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', " + report.MinElement + "," + report.MaxElement + ");";
					//						projectGroup = "var projectGroup = new criteriaGroup(\"tableProject\", 'projectGroup', " + report.MinProject + "," + report.MaxProject + ");";
					//					}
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

		private void BuildCriteriaTree()
		{
			string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
			string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
            if (reportId.ToUpper().Equals("SNAPReport".ToUpper()) || reportId.ToUpper().Equals("FSPSBPS") || reportId.ToUpper().Equals("NDBPRNAP") || reportId.ToUpper().Equals("NDBPRNAPP1") || reportId.ToUpper().Equals("NDBFSPSBPP")||reportId.ToUpper().Equals("NDBKD2APB")||reportId.ToUpper().Equals("KD2BPB"))
			{
				databaseName=NdbConstant.DB_PUBLIC;
			}
            //CR 2321
            if (reportId.ToUpper().Equals("NDBKD2APR")|| reportId.ToUpper().Equals("KD2BPR")) 
            {
                databaseName = NdbConstant.DB_PRELOAD;
            }

            //CR 2424
            //if (reportId.ToUpper().Equals("KD2BPR"))
            //{
            //    databaseName = NdbConstant.DB_PRELOAD;
               
            //}

            switch (reportId.ToUpper())
			{
				case "WICPARTLAT" :
				case "WICPARTFY":		TabMenu.TabId = 12;
					databaseName = NdbConstant.DB_PRELOAD;
					Session["databaseName"] = NdbConstant.DB_PRELOAD;
					Header.Title = "Program Data (Preload Database)";
					Session["ProgramDataReportId"] = reportId;
					break;
			}
            
          
			
            report = ui.GetNdbReport(reportId);
			if (report != null) 
			{
				string instructionLink = "";

				TabMenu.Title = report.Description;
				Header.Title = Header.Title +": " +  report.Description;

                if (IsSSRSReport(report.ReportId))
                {
                    instructionLink = "";
                    disclaimer = "";
                    if (report.ReportId == "SUBMSTATUS")
                    {

                        instructionLink = String.Format(@"&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<a href='../ndb/pdf/{0}%20Instruction.pdf' target='_blank' class=treeItem
                        								title='Instruction of how to run {1}.'>Instruction</a> ", report.Name.Replace(" ", "%20"), report.Name);
                        disclaimer = disclaimerMessage; // "<div align = 'left'>*** Note that this report retrieves data directly from the real-time Food Programs and Reporting System (FPRS) database. The results are up to the moment and therefore may be different from other NDB reports. <br/>>br/> *** The report may time out, if specifying more than three years of data.</div>";

                    }
                    

                    Header.SubTitle = @"<a href=samples/" + report.ReportId + ".htm target='_blank' class=treeItem>View " + report.Name + " sample</a>";
                    Header.SubTitle = Header.SubTitle + instructionLink;
                    //change button text from "Get Report" to "Go to Report" for SSRS reports to avoid user confusion.
                    disclaimer += "<script>document.getElementById('GetReport').value = 'Go to Report';</script>";
                }
                else
                    Header.SubTitle = "<a href=samples/" + report.ReportId + ".htm target='_blank' class=treeItem>View " + report.Name + " sample</a>";

				int cutoff =   GetReportCutOffTime(reportId, databaseName);
                //if (reportId.ToUpper().Equals("SNAPWEBTAB"))
                //    cutoff = ui.GetNdbCutOffTime(NdbConstant.DB_PRELOAD);
				if(reportId.ToUpper().Equals("SNAPREPORT"))
				{
					int remainderMonth=cutoff%100;
					if (remainderMonth==12)
					{
						cutoff=(cutoff/100)*100+ 12; 
					}
					else if (remainderMonth==1||remainderMonth==2)
					{
						cutoff=(cutoff/100-1)*100+ 12;
					}
					else if (remainderMonth==3||remainderMonth==4||remainderMonth==5)
					{
						cutoff=(cutoff/100)*100+ 3;
					}
					else if (remainderMonth==6||remainderMonth==7||remainderMonth==8)
					{
						cutoff=(cutoff/100)*100+ 6;
						
					}
					else if (remainderMonth==9||remainderMonth==10||remainderMonth==11)
					{				
						cutoff=(cutoff/100)*100+ 9;
					
					}
					
				}
                //if (report.ReportId.Equals("FSPSBPS"))
                //{
                //    cutoff = 201409;
                //}
				string head1 = "<table cellspacing=0 cellpadding=0 width=100% bgcolor=#6699cc border=0><tr><td><img height=20 alt='left curve' src='../images/left_curve.gif' width=10></td><td align=middle><div class=clsReportCriteriaHead align=center>";
				string head2 = "</div></td><td align=right><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
				string head3 = "<table cellspacing=0 cellpadding=1 width=100% bgcolor=#6699cc border=0><tr><td valign=center align=middle><div id='";
				string head4 = "'></div></td></tr></table><br>";

					
				if (report.MinLocation > 0) 
				{
					locationTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgLocation' src='../images/buttonUncheck.gif' border=0>Location</h2><div id=\"treeLocation\"></div></div>";
					switch(reportId.ToUpper())
					{
						case "SNAR004R1":
						case "SNAR021R1":
						case "SNAR022R1":
						case "SNAR023R1":
						case "SNAR025R1":
						case "SNAR063R1":
						case "SNAR081R1":
						case "SNAR121R3":
						case "SNAR122R3":
						case "SNAR124R3":
						case "SNAR133R2":
						case "SNAR141R1":
						case "SNAR143R1":
						case "SNCT002R1":
						case "SNCT004R1":
						case "SNCT013R1":
						case "SNCT014R1":
						case "SNCT015R1":
						case "SNCT022R1":
						case "SNCT023R1":
						case "SNCT024R1":
						case "SNCT025R1":
						case "SNCT027R1":
						case "SNCT027R2":
						case "SNCT027R3":
						case "SNCT027R4":
						case "SNCT027R5":
						case "SNCT027R6":
						case "SNCT028R1":
						case "SNCT028R2":
						case "SNCT031R1":
						case "SNFA003R1":
						case "SNFA009R1":
						case "SNFA013R4":
						case "SNFA015R2":
						case "SNFA016R1":
						case "SNFA019R1":
						case "SNFA020R1":
						case "SNFA021R1":
						case "SNFA022R1":
						case "SNFA038LR1":
						case "SNFA038LR2":
						case "SNFA111R1":
                        case "SNFA111R2":
						case "SNFA120R1":
						case "SNFA138R1":
						//Recovery act canned reports. MAbuAmara
						case "RACNNSLPR1":
						case "RAFDPIRR1":
						case "RASNAPR1":
						case "RATEFAPR1":
						case "CNFFVPFY":
						case "RAWICCFOOD":
						case "RAWICCNSA":
						case "RAWICEBT":
						case "RAWICMISC":
						case "RAWICSAM":
						// end of recovery act 
						case "FDDR1":
						case "FDDR2":
						case "SNAP22R1":
						/*
						 * three new programs
						 */
						case "CN-ARTMII":
						case "CN-NSLPE":
						case "CN-DCV":

						/*
						 * Four New Programs 
						 */ 
						case "CN-DCI":
						case "CN-SFSP":
						case "CNFSMIPSUS":
						case "WICTECHSAM":
						case "CN-TN":

						/*
						 * FPRS 5.12
						 */
						case "CN-FSMI-GE":
						case "CN-FSMI-FS":
						case "TEFAPINFGE":
						case "SNAP-HIP":
						case "CN-FSMI":
						case "CN-ARTMI":
						case "TEFAPINFRU":
						/*
						   * FPRS 5.13
						*/
						case "CN-CGP":
						case "CNCACFPCCW":
						case "CN-HFC":
                        case "FS-ED-OR":
						case "FS-CE":
						case "SNAP-IP":	
						/*
						 * FPRS 5.15
						 * */
						case "WICTECSTND":
						case "WICTECHMIS":
						case "CNSFSPWIC":
						case "CNSFSPHDFB":
						case "CNSFSPSNAP":

						/*
						 * FPRS 6.1
						 * */
						case "SNAP-ED":

                        /*
							* FPRS 5.20
							* */
                        case "SNAP-AAFFI":
                        case "WICBFBO2Y":
                       /*
                        * FPRS 5.23
                        * */
                        case "CNSFSPWICF":
                        /*
                        * CR 2501
                        * */
                        case "CNSFSPWICF5":
                        /*
                         * FPRS 5.25                          
                         */
                        case "SNAP-NAC": 
                        case "WIC-NEI":

                        /*
                        * FPRS 5.26                          
                        */
                        case "CNHHFKAADM":
                        case "CNF2SIMPL":
                        
                        /*
                         * FPRS 5.28
                         * */
                        case "CNF2SPLAN":
                        case "SNAP-FARM":
                        case "FDPNE-2YR":
                        /*
                         * FPRS 5.31
                         */
                        case "SBP":
                        case "SNAP-PTI":
                        case "SNFA004R1":
                        /*
                         * FPRS 6.2
                         */
                        case "CNF2SSUPP":
                        case "CNF2STEAM":

                        /*
                          * FPRS PDCR
                        */                        
                        case "WIC-INF.MIS":
                        case "WIC-INF.EBT":

                        /*
                         * FPRS PDCR 6.5.0.1
                         */ 
                        case "CN-NSLPE2":

                        /*
                         * FPRS PDCR6.6.0.1
                         */ 

                        case "CNCACFPAUD":
                        case "CN-TERR":
                        /*
                         * FPRS Release 6.7
                         */
                        case "CNF2SEVENT":
                        case "CNHHFKADEM":
                        case "WICSPGMINI":
                        /*
                         * FPRS Release 6.7.0.1
                         */
                        case "CNFSMICMTS":
                        case "WIC-BFLSC":
                        case "NDBHHFKADM":

                        /*
                         * Release 20150227
                         */
                        case "CNOPSRCPNC":
                        case "CNOPSLWPSS":
                        
                        /*
                         * Release 20150317
                         */
                        case "CNPROSTNRD":

                            /*
                             * CR2161
                             */

                        
                        //CR 2223, 2224, 2225
                        case "CN-ICN":
                        case "CN-ICN-FS":
                        case "CN-ICN-GE":

                        //CR 2236, 2237, 2238
                        case "WICTECHADM":
                        case "WICEBTPLAN":
                        case "WICEBTIMPL":
                       // CR2249,2250,2251
                        case "CNTECHINVT":
                        case "WICMISIMPL":
                        case "WICMISPLAN":
                        //CR559
                        case "CNF2SPLANQ":
                        //CR2310
                        case "CNCACFPTRA":
                        //CR2346
                        case "CNSFSPSNFF":
                        //CR 2354
                        case "CNCACFPMTR":
                        //CR 2357
                        case "CNICNSTAR":
                        case "CNF2STRNCU":
                        case "CNFSMIPROS":
						case "FBCI":
                        //CR 2406,2393,2394,2395
                        case "CN-ALLIED":
                        case "CNSFSPRDEM":
                        case "CNTNINNOV":
                        case "CNTNESTAR":
                        case "FD-TRADEMI":
                        //CR 2321
                        case "NDBKD2APR":
                        case "NDBKD2APB":
                        //CR 2504
                        case "PCFCRSAEO":
                        case "PCNCRSAEO":
                        case "PCNCRRSAA":
                        //CR 2505
                        case "CNF2STRNKY5":
                        //CR 2525
                        case "PCNFFASSO":
                        //CR 2527
                        case "CNSBP":
                        //CR 2533
                        case "CNCCC":
                        //CR 2548
                        case "CNF2SRELL":
                        //CR 2563
                        case "CNF2SNINST":
                        //CR 2562
                        case "WICINF2YR":
                        //CR 2575
                        case "PCNANSLPE":
                        //CR 2587
                        case "CNOPSEA":
                        //CR 2581
                        case "PCNCHRA":
                        //CR 2582
                        case "PCNCHTG":
                        //CR 2590
                        case "CNSBPEXP":
                        //CR 2614
                        case "CNPROCUTRA":
                        //CR 2620
                        case "CNF2SCT":
                        //CR 2608
                        case "CNTIFCAG":
                        //CR 2632
                        case "CNHMISUMMI":
                        //CR 2639
                        case "CNOPSS23":


                            locationTree = GetLocationTree(report.LocationCriteria, false);
											break;
						default:			locationTree = GetLocationTree(report.LocationCriteria, true);
											break;
					}
					locationHead = head1 + report.MinLocation + ((report.MaxLocation > report.MinLocation) ? " - " + report.MaxLocation : "") + " Location" + ((report.MaxLocation > 1) ? "s" : "") + head2 + head3 + "tableLocation" + head4;
					//locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', " + report.MinLocation + "," + report.MaxLocation + ");";
				}

				if (report.MinTime > 0) 
				{
					timeTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgTime' src='../images/buttonUncheck.gif' border=0>Time</h2><div id=\"treeTime\"></div></div>";
					timeTree = GetTimeTree(report.TimeCriteria, cutoff); 
					timeHead = head1 + report.MinTime + ((report.MaxTime > report.MinTime) ? " - " + report.MaxTime : "") + " Time" + ((report.MaxTime > 1) ? "s" : "") + head2 + head3 + "tableTime" + head4;
					//timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', " + report.MinTime + "," + report.MaxTime + ", true);";
				}

				if (report.MinElement > 0) 
				{
					elementTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgElement' src='../images/buttonUncheck.gif' border=0>Element</h2><div id=\"treeElement\"></div><div id=\"treeElementForm\"></div></div>";
					elementTree = GetElementTree();
					//elementTree = GetElementTreeByProgram();
					//elementFormTree = GetElementTreeByForm();
					elementHead = head1 + report.MinElement + ((report.MaxElement > report.MinElement) ? " - " + report.MaxElement : "") + " Element" + ((report.MaxElement > 1) ? "s" : "") + head2 + head3 + "tableElement" + head4;
					//elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', " + report.MinElement + "," + report.MaxElement + ");";
				}
				else 
					elementTree = "var treeElement = null;";

				if (report.MinProject > 0)
				{
					projectTree = GetProjectTree(report.ProjectCriteria);
					if (reportId.ToUpper() == "SNPA101R1")
					{
						projectTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgProject' src='../images/buttonUncheck.gif' border=0>Program</h2><div id=\"treeProject\"></div></div>";
						projectHead = head1 + report.MinProject + ((report.MaxProject > report.MinProject) ? " - " + report.MaxProject : "") + " Program" + ((report.MaxProject > 1) ? "s" : "") + head2 + head3 + "tableProject" + head4;
					}
					else
					{
						projectTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgProject' src='../images/buttonUncheck.gif' border=0>Project</h2><div id=\"treeProject\"></div></div>";
						projectHead = head1 + report.MinProject + ((report.MaxProject > report.MinProject) ? " - " + report.MaxProject : "") + " Project" + ((report.MaxProject > 1) ? "s" : "") + head2 + head3 + "tableProject" + head4;
					}
				}
						

				if (report.ShowPercentage) 
				{
					ratioHead = head1 + "1 Ratio"  + head2 + head3 + "tableRatio" + "'>";
					ratioHead += "<table id=" + "ratioTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
					ratioHead += "<tr><td valign=center><ul class=clsReportCriteriaBullet><li type=disc><font style='color: #003399'>" ;
					ratioHead += "<Input Type=\"text\", name=\"inputRatio\", size = 2, value=\"30\" onBlur= \"ratioCheck()\" style='font-size:100%'></input>" + "%</font></li></ui></td>";
					ratioHead += "<td valign=center width=15%>";
					ratioHead += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
					ratioHead += "</td></tr></table>" + "</div></td></tr></table>";
				}

//				if (report.Name == "FSFA001R1") 
                if (report.Name == "SNAP-R1" || report.Name == "SNAP-R1A") 
				{
					remarkHead = head1 + "Remark"  + head2 + head3 + "tableRemark" + "'>";
					remarkHead += "<table id=" + "remarkTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
					remarkHead += "<tr><td valign=center><font style='color: #003399'>" ;
					remarkHead += "<Input Type=\"checkbox\", id=\"inputRemark\", name=\"inputRemark\"></input>" + "Remark Only</font></td>";
					remarkHead += "<td valign=center width=15%>";
					remarkHead += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
					remarkHead += "</td></tr></table>" + "</div></td></tr></table>";
				}
				else if ((report.Name == "SNFA021R1") ||
					     (report.Name == "SNFA138R1") ||
						 (report.Name == "SNFA019R1") ||
						 (report.Name == "SNFA038LR1") ||
							(report.Name == "SNFA038LR2") ||
						 (report.Name == "SNFA120R1") ||
					// CER 1585 Mai AbuAmara	 
					(report.Name == "RA-WIC-EBT")||
					(report.Name == "RA-WIC-SAM")||
					(report.Name == "RA-WIC-MISC")||
					(report.Name=="CN-ARTMII")||
					(report.Name=="CN-NSLPE")||
					(report.Name=="CN-DCV")||
					(report.Name=="CN-DCI")||
					(report.Name=="CN-SFSP")||
					(report.Name=="CN-FSMI-PSUS")||
					(report.Name=="WIC-TECH-SAM") ||
					(report.Name=="CN-TN")||

					//FPRS release 5.12
					(report.Name == "CN-FSMI-GE")||
					(report.Name=="CN-ARTMI")||
					(report.Name=="CN-FSMI-FS")||
					(report.Name=="TEFAP-INF.GE")||
					(report.Name=="SNAP-HIP")||
					(report.Name=="CN-FSMI")||
					(report.Name=="TEFAP-INF.RU")||

                     /*
						   * FPRS 5.13
					*/
				  
					(report.Name == "CN-CGP")||
					(report.Name=="CN-CACFP-CCW")||
					(report.Name=="CN-HFC")||
                    (report.Name == "FS-ED-OR") ||
					(report.Name=="FS-CE")||
					(report.Name=="SNAP-IP")||					

					/*
					 * FPRS 5.15
					 */
					(report.Name=="WIC-TEC-STND")||
					(report.Name=="WIC-TECH-MIS")||
					(report.Name=="CN-SFSP-WIC")||
					(report.Name=="CN-SFSP-HDFB")||
					(report.Name=="CN-SFSP-SNAP")||

					/*
					 * FPRS 6.1
					 * */
                    (report.Name == "SNAP-ED") ||

                    /*
                     * FPRS 5.20
                     * */
                    (report.Name == "SNAP-AAFFI") ||

                    (report.Name=="WIC-BF-BO-2Y") ||

					

                     /*
                     * FPRS 5.22
                     * */
                    (report.Name == "CNTN-NONCOMP") ||

                    (report.Name == "WIC-PERICONC") ||
                    /*
                     * FPRS 5.23
                     * */
                    (report.Name == "CN-SFSP-WICF") ||

                    //CR 2501
                     (report.Name == "CN-SFSP-WF") ||

                     /*
                      * FPRS 5.25
                      */
                     (report.Name=="WIC-NEI")|| 
                     (report.Name=="SNAP-NAC")||

                     /*
                     * FPRS 5.26
                     */
                      (report.Name == "CN-F2S-IMPL") ||
                      (report.Name == "CN-HHFKA-ADM") || 
                     /*
                     * FPRS 5.28
                     */
                    (report.Name == "CN-F2S-PLAN") ||
                    (report.Name == "SNAP-FARM")||

                    /*
                     * FPRS 5.29
                     */
                    (report.Name == "FDPNE-2YR")||
                    
					
                    /*
                     * FPRS 5.31
                     */
                     (report.Name == "SBP") ||
                    (report.Name == "SNAP-PTI") ||
                    /*
                     * FPRS 6.2
                     * */
                    (report.Name=="CN-F2S-SUPP") ||
                    (report.Name=="CN-F2S-TEAM") ||
                    /*
                         * FPRS PDCR 6.5.0.1
                         */
                    (report.Name == "WIC-INF.EBT") ||
                    (report.Name == "WIC-INF.MIS") ||
                    (report.Name=="CN-NSLPE2") ||

                    /*
                     * FPRS PDCR 6.6.0.1
                     * */
                    (report.Name=="CN-CACFP-AUDIT")||
                    (report.Name == "CN-TERR") ||
                    /*
                    * FPRS Release 6.7
                    * */

                    (report.Name == "CN-F2S-EVENT") ||
                    (report.Name == "CN-HHFKA-DEMO") ||
                     (report.Name == "WIC-SPG.MINI") ||

                    /*
                     * FPRS Release 6.7.0.1
                     */
                    (report.Name == "CN-FSMI-CMTS") ||
                    (report.Name == "WIC-BFLSC") ||
                    (report.Name == "SNAP-HBHS-PI") ||

                    /*
                     * Release 20150227
                     */
                    (report.Name == "CN-OPS-LWPSS") ||
                    (report.Name == "CN-OPS-RCPNC") ||
                    (report.Name=="CN-PRO-STANDARD")
                    ||
                    /*
                     * CR2161
                     */

                    (report.Name == "CN-FSMI-PROS") ||
                    (report.Name=="SNFA020R1") ||

                    /* CR 2174 */

                    (report.Name == "CN-F2S-TRAIN") 
                                        
                    // CR 2223, 2224, 2225 
                    || (report.Name == "CN-ICN") || (report.Name == "CN-ICN-FS") || (report.Name == "CN-ICN-GE")
                    
                    //CR 2236, 2237, 2238
                    || (report.Name == "WIC-TECH-ADMIN") || (report.Name == "WIC-EBT-PLAN") || (report.Name == "WIC-EBT-IMPL")
                    //CR2249,2250,2251
                    || (report.Name == "CN-TECH-INVT")||(report.Name=="WIC-MIS-IMPL")||(report.Name=="WIC-MIS-PLAN") 
                    //CR2259
                    || (report.Name=="CN-F2S-PLANQ")
                    || (report.Name=="CN-CACFP-TRAIN")
                    //CR2346
                    || (report.Name == "CN-SFSP-SNAPFOOD")
                    || (report.Name == "CN-CACFP-MEALTRAIN") //CR2354
                    || (report.Name == "CN-ICN-STAR") //CR2357
                    || (report.Name == "CN-F2S-TRNCUR") //CR2364
                    || (report.Name == "CN-ALLIED") //CR 2406, 2393,2394,2395
                    || (report.Name == "CN-SFSP-RDEMO") //
                    || (report.Name == "CN-TN-INNOV") //
                    || (report.Name == "CN-TN-ESTAR") //
                    || (report.Name== "FD-TRADE-MITIGATION")
                    || (report.Name == "CN-ICN-CICN") //CR 2452
                    || (report.Name == "CN-F2S-REGGT") //CR 2454
                    || (report.Name == "CN-F2S-SA") //CR 2447
                    || (report.Name == "CN-SFSP-DEMO") //CR 2457
                    || (report.Name == "CN-NSLPE-v5") //CR 2460
                    || (report.Name == "CN-F2S-GATHR") //CR 2478
                    //CR 2504
                    ||(report.Name == "P-CF-CRSA-EO")
                    || (report.Name == "P-CN-CRSA-EO")
                    || (report.Name == "P-CN-CRRSAA")
                    //CR 2505
                    || (report.Name == "CN-F2S-TRNKY")
                    //CR 2525
                    || (report.Name == "PAN-CN-FFCRA-SSO")
                    //CR 2527
                    || (report.Name == "CN-SBP")
                    //CR 2533
                    || (report.Name == "CN-CCC")
                    //CR 2548
                    || (report.Name == "CN-F2S-RACIALEQ")
                    ////CR 2544
                    //|| (report.Name == "PN-WIC-AR-CV")
                    //CR 2563
                    || (report.Name == "CN-F2S-NINST")
                    //CR 2562
                    || (report.Name == "WIC-INF-2YR")
                    //CR 2575
                    || (report.Name == "P-CN-A-NSLPE")
                    //CR 2587
                    || (report.Name == "CN-OPS-EA")
                    //CR 2581
                    || (report.Name == "P-CN-C-H-RA")
                    //CR 2582
                    || (report.Name == "P-CN-C-H-TG")
                    //CR 2590
                    || (report.Name == "CN-SBP-EXP")
                    //CR 2614
                    || (report.Name == "CN-PROCU-TRA")
                    //CR 2620
                    || (report.Name == "CN-F2S-CT")
                    //CR 2608
                    || (report.Name == "CN-TIF-CAG")
                    //CR 2632
                    || (report.Name == "CN-HMI-SUMMI")
                    //CR 2639
                    || (report.Name == "CN-OPS-S-23")


                    )

                {
					fiscalFYQHead  = head1 + "Report Time" + head2 + head3 + "tableFiscalYearQuarter" + "'>";
					fiscalFYQHead += "<table id=" + "fiscalFYQTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
					fiscalFYQHead += "<font style='color: #003399'>";
					fiscalFYQHead += "<tr>";
					fiscalFYQHead += "<td width=20%><div id=\"divFiscalYear\">&nbsp;Report Year:</div></td>";
					//* YL
					fiscalFYQHead += "<td width=80%><SELECT id=\"selectFiscalYear\", name=\"selectFiscalYear\"></SELECT></td>";
					fiscalFYQHead += "</tr>";
					switch (report.Name)
					{
						case "SNFA021R1":	
						case "SNFA019R1":
							fiscalFYQHead += "<tr>";
							fiscalFYQHead += "<td width=20%><div id=\"divQuarter\">&nbsp;Quarter:</div></td>" ;
							fiscalFYQHead += "<td width=80%><SELECT id=\"selectQuarter\", name=\"selectQuarter\">";
							fiscalFYQHead +=     "<OPTION VALUE=\"\"><OPTION VALUE=\"Q1\">Q1<OPTION VALUE=\"Q2\">Q2<OPTION VALUE=\"Q3\">Q3<OPTION VALUE=\"Q4\">Q4";
							fiscalFYQHead +=     "</SELECT></td>";
							fiscalFYQHead += "</tr>";
							break;
						case "SNFA038LR1":
											fiscalFYQHead += "<tr>";
											fiscalFYQHead += "<td width=20%><div id=\"divQuarter\">&nbsp;Quarter:</div></td>" ;
											fiscalFYQHead += "<td width=80%><SELECT id=\"selectQuarter\", name=\"selectQuarter\">";
											fiscalFYQHead +=     "<OPTION VALUE=\"\"><OPTION VALUE=\"Q1\">Q1<OPTION VALUE=\"Q2\">Q2<OPTION VALUE=\"Q3\">Q3<OPTION VALUE=\"Q4\">Q4";
											fiscalFYQHead +=     "</SELECT></td>";
											fiscalFYQHead += "</tr>";
											break;
						case "SNFA038LR2":
							fiscalFYQHead += "<tr>";
							fiscalFYQHead += "<td width=20%><div id=\"divQuarter\">&nbsp;Quarter:</div></td>" ;
							fiscalFYQHead += "<td width=80%><SELECT id=\"selectQuarter\", name=\"selectQuarter\">";
							fiscalFYQHead +=     "<OPTION VALUE=\"\"><OPTION VALUE=\"Q1\">Q1<OPTION VALUE=\"Q2\">Q2<OPTION VALUE=\"Q3\">Q3<OPTION VALUE=\"Q4\">Q4";
							fiscalFYQHead +=     "</SELECT></td>";
							fiscalFYQHead += "</tr>";
							break;
						//1585 Mai AbuAmara
				
                        //Quarterly Report
						case "RA-WIC-SAM":
						case "RA-WIC-MISC":
						case "RA-WIC-CFOOD":
						case "RA-WIC-CNSA":
						case "RA-WIC-EBT":
						/*
						 * CERs 1692,1697,1698
						 */
						case "CN-ARTMII":
						case "CN-NSLPE":
						case "CN-DCV":
                       
						/*
						 * CERs 1705, 1708,1714,1717
						 * */
						case "CN-DCI":
						case "CN-SFSP":
						case "CN-FSMI-PSUS":
						case "WIC-TECH-SAM":
						case "CN-TN":

						/*
						 * FPRS 5.12
						 */
						case "CN-FSMI-GE":
						case "CN-FSMI-FS":
						case "TEFAP-INF.GE":
						case "SNAP-HIP":
						case "CN-FSMI":						
						case "TEFAP-INF.RU":

						/*
							 * FPRS 5.13
						*/
						case "CN-CGP":
						case "CN-CACFP-CCW":
						case "CN-HFC":						
						case "FS-CE":
						case "SNAP-IP":	
						/*
						 * FPRS  5.15
						 * */
                        case "WIC-TEC-STND":
						case "WIC-TECH-MIS":
						case "CN-SFSP-WIC":
						case "CN-SFSP-HDFB":
						case "CN-SFSP-SNAP":

                        /*
                         * FPRS  5.20
                         * */
                        case "SNAP-AAFFI":

					    /*
						 * FPRS 6.1
						 * */
						case "SNAP-ED":

                        /*
                        * FPRS  5.22
                        * */
                        case "CNTN-NONCOMP":
                        case "WIC-PERICONC":
                       
                        /*
                         * FPRS 5.23
                         * */
                        case "CN-SFSP-WICF":

                        /*
                         *CR 2501
                         * */
                        case "CN-SFSP-WF":

                        /*
                         * FPRS 5.25 
                         */
                        case "WIC-NEI":
                        case "SNAP-NAC":

                        /*
                        * FPRS 5.26 
                        */
                        
                        case "CN-F2S-IMPL":
                        /*
                        * FPRS 5.29 
                        */
                        case "FDPNE-2YR":
                        /*
                        * FPRS 5.31
                        */
                        case "SNAP-PTI":
                        case "SBP":

                        /*
                         * FPRS 6.2
                         */
                        case "CN-F2S-SUPP":
                        case "CN-F2S-TEAM":

                        /*
                         * FPRS PDCR
                         */
                        case "WIC-INF.MIS":
                        case  "WIC-INF.EBT":

                        /*
                         *  FPRS PDCR 6.5.0.1
                         * */
                        case "CN-NSLPE2":

                        /*
                         * FPRS PDCR 6.6.0.1
                         * */
                        case "CN-TERR":
                        /*
                        * FPRS Release 6.7
                        */
                        case "CN-HHFKA-DEMO":
                        case "WIC-SPG.MINI":
                        /*
                            * FPRS Release 6.7.0.1
                        */
                         case "CN-FSMI-CMTS":
                         case "WIC-BFLSC":
                         case "SNAP-HBHS-PI":
                         case "CN-OPS-LWPSS":
                         case "CN-OPS-RCPNC":
                         case "FS-ED-OR":
                        //Release 20150317
                        case "CN-PRO-STANDARD":

                        /*
                         * CR2161
                         */
                        case "CN-FSMI-PROS":
                        case "SNFA020R1":
                        /* CR 2174 */
                        case "CN-F2S-TRAIN":

                        //CR 2223, 2224, 2225
                        case "CN-ICN":
                        case "CN-ICN-FS":
                        case "CN-ICN-GE":

                        //CR 2236, 2237, 2238
                        case "WIC-TECH-ADMIN":
                        case "WIC-EBT-PLAN":
                        case "WIC-EBT-IMPL":
                        //CR2249,2250,2251
                        case "CN-TECH-INVT":
                        case "WIC-MIS-IMPL":
                        case "WIC-MIS-PLAN":
                        //CR2259
                        case "CN-F2S-PLANQ":
                        //CR2310
                        case "CN-CACFP-TRAIN":
                        //CR2346
                        case "CN-SFSP-SNAPFOOD":
                        case "CN-ICN-STAR":
                        case "CN-F2S-TRNCUR":
                        //CR 3406, 2393,2394,2395
                        case "CN-ALLIED":
                        case "CN-SFSP-RDEMO":
                        case "CN-TN-INNOV":
                        case "CN-TN-ESTAR":
                        case "FD-TRADE-MITIGATION":
                        //CR 2452
                        case "CN-ICN-CICN":
                        //CR 2454
                        case "CN-F2S-REGGT":
                        //CR 2447
                        case "CN-F2S-SA":
                        //CR 2457
                        case "CN-SFSP-DEMO":
                        //CR 2460
                        case "CN-NSLPE-v5":
                        //CR 2478
                        case "CN-F2S-GATHR":
                        //CR 2504
                        case "P-CF-CRSA-EO":
                        case "P-CN-CRSA-EO":
                        case "P-CN-CRRSAA":
                        //CR 2505
                        case "CN-F2S-TRNKY":
                        //CR 2525
                        case "PAN-CN-FFCRA-SSO":
                        //CR 2527
                        case "CN-SBP":
                        //CR 2533
                        case "CN-CCC":
                        //CR 2548
                        case "CN-F2S-RACIALEQ":
                        ////CR 2544
                        //case "PN-WIC-AR-CV":

                        //CR 2563
                        case "CN-F2S-NINST":

                        //CR 2575
                        case "P-CN-A-NSLPE":
                        //CR 2575
                        case "CN-OPS-EA":
                        //CR 2581
                        case "P-CN-C-H-RA":
                        //CR 2582
                        case "P-CN-C-H-TG":
                        //CR 2590
                        case "CN-SBP-EXP":
                        //CR 2614
                        case "CN-PROCU-TRA":
                        //CR 2620
                        case "CN-F2S-CT":
                        //CR 2608
                        case "CN-TIF-CAG":
                        //CR 2632
                        case "CN-HMI-SUMMI":
                        //CR 2639
                        case "CN-OPS-S-23":


                            fiscalFYQHead += "<tr>";
							fiscalFYQHead += "<td width=20%><div id=\"divQuarter\">&nbsp;Quarter:</div></td>" ;
							fiscalFYQHead += "<td width=80%><SELECT id=\"selectQuarter\", name=\"selectQuarter\">";
							fiscalFYQHead +=     "<OPTION VALUE=\"\"><OPTION VALUE=\"Q1\">Q1<OPTION VALUE=\"Q2\">Q2<OPTION VALUE=\"Q3\">Q3<OPTION VALUE=\"Q4\">Q4";
							fiscalFYQHead +=     "</SELECT></td>";
							fiscalFYQHead += "</tr>";
							break;

                        //semi-Annual report 
						case "CN-ARTMI":
                        //case "FS-ED-OR":  CR 2076
                        case "CN-F2S-PLAN":
                        case "CN-F2S-EVENT":

							fiscalFYQHead += "<tr>";
							fiscalFYQHead += "<td width=20%><div id=\"divQuarter\">&nbsp;Quarter:</div></td>" ;
							fiscalFYQHead += "<td width=80%><SELECT id=\"selectQuarter\", name=\"selectQuarter\">";
							fiscalFYQHead +=     "<OPTION VALUE=\"\"><OPTION VALUE=\"Q2\">Q2<OPTION VALUE=\"Q4\">Q4";
							fiscalFYQHead +=     "</SELECT></td>";
							fiscalFYQHead += "</tr>";
							break;
							
					}
					fiscalFYQHead += "<tr><td colspan=2>&nbsp;Note: If Report Time is not selected, the latest report will be provided. "+"</td></tr></font></table>" + "</td></tr></table>";
				}
				else if (report.Name == "SNAR133R2") 
				{
					factorHead = head1 + "Factor"  + head2 + head3 + "tableFactor" + "'>";
					factorHead += "<table id=" + "factorTable" + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
					//					factorHead += "<tr><td valign=center><font style='color: #003399'>" ;
					//					factorHead += "&nbsp;Adjusted Factor:&nbsp;&nbsp;<Input Type=\"textbox\", id=\"inputAdjustedFactor\", name=\"inputAdjustedFactor\"></input><br>";
					//					factorHead += "&nbsp;Inflated Factor:&nbsp;&nbsp;&nbsp;<Input Type=\"textbox\", id=\"inputInflatedFactor\", name=\"inputInflatedFactor\"></input></font></td>";
					//					factorHead += "<td valign=center width=15%>";
					//					factorHead += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
					//					factorHead += "</td></tr></table>" + "</div></td></tr></table>";
					factorHead += "<font style='color: #003399'>";
					factorHead += "<tr>";
					factorHead += "<td width=108px>&nbsp;Adjusted Factor:</td>" ;
					factorHead += "<td><Input Type=\"text\", id=\"inputAdjustedFactor\", name=\"inputAdjustedFactor\" size=8></input></td>";
					factorHead += "</tr>";
					factorHead += "<tr>";
					factorHead += "<td>&nbsp;Inflated Factor:</td>" ;
					factorHead += "<td><Input Type=\"text\", id=\"inputInflatedFactor\", name=\"inputInflatedFactor\" size=8></input></td>";
					factorHead += "</tr>";
					factorHead += "</table>" + "</div></td></tr></table>";
				}

				locationGroup = "var locationGroup = new criteriaGroup(\"tableLocation\", 'locationGroup', " + report.MinLocation + "," + report.MaxLocation + ");";
				timeGroup = "var timeGroup = new criteriaGroup(\"tableTime\", 'timeGroup', " + report.MinTime + "," + report.MaxTime + ", true);";
				elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', " + report.MinElement + "," + report.MaxElement + ");";
				projectGroup = "var projectGroup = new criteriaGroup(\"tableProject\", 'projectGroup', " + report.MinProject + "," + report.MaxProject + ");";
			}
		}


			private int GetReportCutOffTime(string reportId, string databaseName){
                if (reportId.ToUpper().EndsWith("WEBTAB"))
                    databaseName = NdbConstant.DB_PRELOAD;
                else if (reportId.ToUpper().EndsWith("WEBTABP"))    //CR 2494
                    databaseName = NdbConstant.DB_PRELOAD;
            int rt= Request["cutoff"] != null ? Convert.ToInt32(Request["cutoff"]) : ui.GetNdbCutOffTime(databaseName);

                if (databaseName.Equals("ANALYSIS"))
                    rt = rt + 1;
                else
                    rt = rt + 2;
				
				int backOff = 0;

				switch (reportId.ToUpper())
				{
					case "WIC131" :		
					case "RACNNSLPR1":	
					case "RAWICCFOOD":	
					case "RAWICCNSA" :	
					case "RAWICEBT"	 :	
					case "RAWICSAM"	 :	
					case "RAWICMISC" :	
					case "RATEFAPR1":   
					case "RAFDPIRR1":   
					case "RASNAPR1":   
                    case "FSFA007R1":   

                    ////CR 2149 & 2589
                    //case "NDBPRNAPA": 

                    ////CR 2149 & 2589
                    //case "NDBPRNAPA1":

                    //CR 2221
                    //case "SNAPKD1P":
                    case "FSPA017R2": 
                    //CR 2321
                    case "NDBKD2APR":
                    //CR 2424
                    case "KD2BPR":
                    backOff = 1;
                        break;

					case "SNAR041R1" :	//Child Nutrition
					case "SNAR042R1" :
					case "SNAR045R1" :
					case "SNAR046R1" :
					case "SNAR065R1" :
					case "SNAR081R1" :
					case "SNFA001R1" :
					case "SMI"       :
					case "SNCT002R1" :	//Food Distribution
					case "SNCT013R1" :
                    case "SNCT013R2":
                    case "SNCT014R1" :
					case "SNCT022R1" :
					case "SNCT023R1" :
					case "SNCT024R1" :
					case "SNCT025R1" :
					case "SNCT027R1" :
					case "SNCT027R2" :
					case "SNCT027R3" :
					case "SNCT028R1" :
					case "SNFA039R1" :
					case "SNAR123R3" :	//WIC
					case "SNAR122R3":
					case "SNAR121R3":
					case "SNAR124R3" :
					case "WILATEST" :	
					case "CCLATEST" : 
					case "FSLATEST" :
					case "FSLATEHH" :
					case "SBLATEST" :
					case "SS2A": 
					case "SLLATEST" :
					
					case "SNAPWEBTAB" :
                    //CR 2494
                    case "SNAPWEBTABP":
					case "NSLPWEBTAB" :
					case "SBPWEBTAB" :
					case "SMPWEBTAB" :
					case "CACFWEBTAB" :
					case "SFSPWEBTAB" :
					case "NSSCWEBTAB" :
					case "WICWEBTAB" :		
					case "CSFPWEBTAB" :	
					case "FDPIWEBTAB" :	
					case "TEFAWEBTAB" :	
					case "SMRYWEBTAB" :
                    //CR2213
                    //case "SNAPKD1P":
	
						/*
						 * CERs 1692,1697,1698
						 */
					case "CN-ARTMII":
					case "CN-NSLPE":
					case "CN-DCV":
                       
						/*
						 * CERs 1705, 1708,1714,1717
						 * */
					case "CN-DCI":
					case "CN-SFSP":
					case "CNFSMIPSUS":
					case "WICTECHSAM":
					case "CN-TN":

						/*
						 * FPRS 5.12
						 */
					case "CN-FSMI-GE":
					case "CN-FSMI-FS":
					case "TEFAPINFGE":
					case "SNAP-HIP":
					case "CN-FSMI":
					case "CN-ARTMI":
					case "TEFAPINFRU":
					 /*
						* FPRS 5.13
					 */
					case "CN-CGP":
					case "CNCACFPCCW":
					case "CN-HFC":
                    case "FS-ED-OR":
					case "FS-CE":
					case "SNAP-IP":

				   /*
					* FPRS 5.15 
					*/
					case "CNSFSPSNAP":
					case "CNSFSPHDFB":
					case "CNSFSPWIC":
					case "WICTECHMIS":
					case "WICTECSTND":

                    case "SNAPREPORT":
					case "FSPSBPS":
                    case "WICBFBO2Y":

                    /*
                     * FPRS 5.25
                     * */
                    case "SNAP-NAC":
                    case "WIC-NEI":
                    /*
                     * FPRS 5.26
                     * */
                    case "CN-HHFKA-ADM":
                    case "CN-F2S-IMPL":

                   /*
                    * FPRS 5.28
                    */
                    case "CNF2SPLAN":
                    case "SNAP-FARM":


                    /*
                     * FPRS 5.29
                     */
                    case "FDPNE-2YR":
                    case "SFACPBR":


                    /*
                     * FPRS 5.31
                     */
                    case "SBP":
                    case "SNAP-PTI": 
                    //case "SNAPKD1P":
                    /*
                     * FPRS 6.2
                     * */
                    case "CNF2SSUPP":
                    case "CNF2STEAM":

                    /*
                    * FPRS PDCR
                    * */
                    case "WICINF.MIS":
                    case "WICINF.EBT":    
                
                        /*
                         * FPRS PDCR 6.5.0.1
                         * */
                    case "CN-NSLPE2":
                       /*
                          * FPRS PDCR 6.6.0.1
                       * */
                    case "CNCACFPAUD":
                    case "CN-TERR":

                    /*
                       * FPRS Release 6.7
                    */
                    case "CNF2SEVENT":
                    case "CNHHFKADEM":
                    case "WICSPGMINI":
                    /*
                        * FPRS Release 6.7.0.1
                    */

                    case "CNFSMICMTS":
                    case "WIC-BFLSC":
                    /*
               * FPRS Release 6.8.0.3
           */

                    case "SNAPHBHSPI":
                    /*
                     * FNS-742 Remark Output Report 
                     */
                    case "NDBREK742":
                /*
                 * Release 20150227
                 */
                    case "CNOPSLWPSS":
                    case "CNOPSRCPNC":
                    case "CNPROSTNRD":
                    case "NDBPRNAP":
                    case "NDBPRNAPP1":
                /*
                 *CR2161 
                 */
                    case "CNFSMIPROS":
                /*
                 * CR2144 
                 */
                    case "NDBRPT828":
                /* CR 2178 */
                    case "NDBFSPSBPP":
                    case "NDBFSPSBPR":
                    //case "FSPA017R2":
                // CR 2223, 2224, 2225 
                    case "CN-ICN":
                    case "CN-ICN-FS":
                    case "CN-ICN-GE":

                // CR 2236, 2237, 2238
                    case "WICTECHADM":
                    case "WICEBTPLAN":
                    case "WICEBTIMPL":
                // CR2249,2250,2251
                    case "CNTECHINVT":
                    case "WICMISIMPL":
                    case "WICMISPLAN":
                //CR2259
                    case "CNF2SPLANQ":
                //CR2310
                    case "CNCACFPTRA":
                //CR2321
                    case "NDBKD2APB":
                //CR2346
                    case "CNSFSPSNFF":
                //CR2354
                    case "CNCACFPMTR":
                //CR2357
                    case "CNICNSTAR":
                    case "CNF2STRNCU":
                //CR 2406, 2395,2394,2393
                case "CN-ALLIED":
                case "CNSFSPRDEM":
                case "CNTNINNOV":
                case "CNTNESTAR":
                case "FD-TRADEMI":
                //CR 2424
                case "KD2BPB":
                //CR 2525
                case "PCNFFASSO":
                //CR 2527
                case "CNSBP":
                //CR 2533
                case "CNCCC":
                //CR 2548
                case "CNF2SRELL":
                
                //CR 2556
                case "NDBSNAPR9A":

                //CR 2563
                case "CNF2SNINST":

                //CR 2562
                case "WICINF2YR":

                //CR 2575
                case "PCNANSLPE":

                //CR 2587
                case "CNOPSEA":
                //CR 2581
                case "PCNCHRA":
                //CR 2582
                case "PCNCHTG":
                //CR 2590
                case "CNSBPEXP":
                //CR 2614
                case "CNPROCUTRA":
                //CR 2620
                case "CNF2SCT":
                //CR 2608
                case "CNTIFCAG":
                //CR 2632
                case "CNHMISUMMI":
                //CR 2639
                case "CNOPSS23":

                    backOff = 2;
										break;
                /* CR 2176 */
                    case "SS2F777SAE":
										
					case "WICPARTFY" :	/*
										 * For this report show up to previous FY
										 * E.g. if 200305, return 200209.
										 *      if 200310, return 200309.
										 */
						                if ((rt % 100) < 10)
											rt = rt - (rt % 100) - 100 + 9;
										else
											rt = rt - (rt % 100) + 9;
										break;

                    //case "FSPA017R2":
                    //case "AFSPA017R2": rt = 200909;
                    //                    break;
				}

				if (backOff > 0)
					rt = (rt % 100 > backOff) ? rt-backOff: ( (rt-100)+12-backOff);

				return rt;
			}

		private string GetLocationTree(string locationType, bool includeDOD) 
		{
			string cacheName;
			bool IsCSFP_SUP;

			string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"].ToUpper();
			switch (reportId)
			{
				case "SNCT027R4":
				case "SNCT027R5":
				case "SNCT027R6":
				case "SNCT028R2":
				case "SNCT031R2":	IsCSFP_SUP = true;
									break;
				default:			IsCSFP_SUP = false;
									break;
			}

			if (IsCSFP_SUP)
				cacheName = CACHE_LOCATIONTREE + "CSFPSUP";
            //CR 2498
            //else if (reportId.ToUpper().StartsWith("EARS") || reportId.ToUpper().StartsWith("NDBEARS"))
            else if (reportId.ToUpper().Equals("EARSITEM1") || reportId.ToUpper().StartsWith("NDBEARS"))
                cacheName = CACHE_LOCATIONTREE_NO_DOD + locationType + "52States";
                // CR 2498
				//cacheName = CACHE_LOCATIONTREE_NO_DOD + locationType + "53States";
            else if (reportId.ToUpper().StartsWith("NDBKD2AP")) //CR2321
                cacheName = CACHE_LOCATIONTREE_NO_DOD + locationType + "53StatesKD2A";
			else if (includeDOD)
				cacheName = CACHE_LOCATIONTREE + locationType;
			else
				cacheName = CACHE_LOCATIONTREE_NO_DOD + locationType;

			if (context.Cache[cacheName] == null) 
			{
				
				StringBuilder s = new StringBuilder();

				if (locationType.IndexOf("X") >= 0)
				{
					s.Append("lX = new node(\"ALL\",");
					s.Append("1,"); //folderType
					s.Append("1,"); //Open Or Closed
					s.Append("\"" + TREE_TARGET_LOCATION + "\","); //Url
					s.Append("\"X\");\n");
					

					if ((locationType.IndexOf("U") >= 0) ||	(locationType.IndexOf("R") >= 0) || 
						(locationType.IndexOf("S") >= 0) || (locationType.IndexOf("A") >= 0))
					{
						s.Append("l0 = lX.appendNode(new node(\"US\",");
						s.Append("2,"); //folderType
						s.Append("1,"); //Open Or Closed
						s.Append((locationType.IndexOf("U") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
						s.Append("\"0\"));\n");
					}
				}
				else
				{
					s.Append("l0 = new node(\"US\",");
					s.Append("1,"); //folderType
					s.Append("1,"); //Open Or Closed
					s.Append((locationType.IndexOf("U") >= 0) ? "\"" + TREE_TARGET_LOCATION + "\"," : "null,"); //Url
					s.Append("\"0\");\n");
				}

				if (locationType.IndexOf("R") >= 0 || locationType.IndexOf("S") >= 0 || locationType.IndexOf("A") >= 0) 
				{
					DataSet ds;

					if (IsCSFP_SUP)
						ds = ui.GetLocationCSFPSUP();
                    //CR 2498
                    //else if (reportId.ToUpper().StartsWith("EARS") || reportId.ToUpper().StartsWith("NDBEARS"))
                    else if (reportId.ToUpper().Equals("EARSITEM1") || reportId.ToUpper().StartsWith("NDBEARS"))
                    ds = ui.Get52StatesLocation();
                        // CR 2498
						//ds = ui.Get53StatesLocation();
                    else if (reportId.ToUpper().StartsWith("NDBKD2AP")) //CR 2321
                        ds = ui.GetNDBKD2aStatesLocation();
					else if (includeDOD)
						ds = ui.GetLocation();
					else
						ds = ui.GetLocationNoDOD();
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
				if (locationType.IndexOf("X") >= 0)
					s.Append("var treeLocation = new treeView(); treeLocation.topNode = lX; treeLocation.div = \"treeLocation\"; treeLocation.target = \"tableLocation\"; treeLocation.drawTree();");
				else
					s.Append("var treeLocation = new treeView(); treeLocation.topNode = l0; treeLocation.div = \"treeLocation\"; treeLocation.target = \"tableLocation\"; treeLocation.drawTree();");
				context.Cache[cacheName] = s.ToString();
			}
			return (string)context.Cache[cacheName];
		}

		private string GetTimeTree(string timeType, int cutoff) 
		{
			//string cacheName = CACHE_TIMETREE + timeType + cutoff;
			int cutoffMonth = cutoff % 100;
			int cutoffMonthOfQuarter = ((cutoffMonth % 3) == 0) ? 3 : (cutoffMonth % 3);
			int cutoffMonthOfYear = (cutoffMonth > 9) ? (cutoffMonth - 9) : (cutoffMonth + 3);
			int cutoffQuarter = (cutoffMonth > 9) ? 1 : ((cutoffMonth + 5) / 3);
			int cutoffYear = (cutoff / 100) + ((cutoffMonth > 9) ? 1 : 0);

			int beginYear;
			bool isCSFPSUP = false;
			string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
			
			//for NSLPStRev, to set cutoffYear is the latest Schollyear in TStateRevenueMatch
			if (reportId == "NSLPStRev")
			{
				Lookup lookup = new Lookup();
				cutoffYear = lookup.GetStateSchoolYear();
			}

			switch (reportId.ToUpper())
			{
				/***************
				 * For Form 44
				 **************/ 
				case "SNAR065R1" :  beginYear = 2001;
								    break;
				/***********************
				 * For Form 152 and 153
				 ***********************/ 
				case "SNCT002R1" :
				case "SNCT004R1" :
				case "SNCT013R1" :
				case "SNCT014R1" :
				case "SNCT015R1" :
				case "SNCT022R1" : 
				case "SNCT023R1" :
				case "SNCT024R1" :
				case "SNCT025R1" :
				case "SNCT027R1" :
				case "SNCT027R2" :
				case "SNCT027R3" :
				case "SNCT028R1" :  beginYear = 1996;
									break;

				/***********************
				 * For CSFP-SUP
				 * ********************/
				case "NSLPSTREV" :
				case "SNCT027R4" :
				case "SNCT027R5" :
				case "SNCT027R6" :
				case "SNCT028R2" :	
				case "SNCT031R2" :  beginYear = 2006;
									isCSFPSUP = true;
									break;

				/***********************************************
				 * For NSLP State Revenue Matching Requirements
				 **********************************************/
//				case "NSLPSTREV" :	//beginYear = 2006;
//									string minMaxSY = ui.GetNSLPStateRevenueMatchingMinMaxSY();
//									beginYear = Convert.ToInt32(minMaxSY.Substring(0,4));
//									cutoffYear = Convert.ToInt32(minMaxSY.Substring(5,4));
//									break;

				/***********************
				 * For Form 269A (SHORT)
				 **********************/
				case "SNFA019R1" :
				case "SNFA020R1" :
				case "SNFA021R1" : 
				case "SNFA022R1" : beginYear = 2006;break;
				case "SNFA038LR2" : beginYear = 2004;break;
				case "FBCI": beginYear = 2006;
					break;
				case "SNFA111R1" : beginYear = 2005;
								   break;	
				case "SNFA111R2" : beginYear = 2008;
					break;	
				case "SNFA120R1" : 
				case "SNFA138R1" : beginYear = 2004;
								   break;
				/****************
				 * For Form 683
				 * *************/
				case "SNAR141R1" :  beginYear = 1994;
									break;


				/****************
				 * For Form 683A
				 * *************/

				case "SNFA111R2F" : beginYear = 2008;
					break;	
				case "SNFA111R2P" : beginYear = 2008;
					break;
				//CER 1585 Mai AbuAmara
				case "RACNNSLPR1" : beginYear = 2009;
					break;
				case "RAWICEBT" : beginYear = 2009;
					break;
				case "RAWICCFOOD" : beginYear = 2009;
					break;
				case "RAWICSAM" : beginYear = 2009;
					break;
				case "RAWICMISC" : beginYear = 2009;
					break;
				case "RAWICCNSA" : beginYear = 2009;
					break;               
				case "RATEFAPR1": beginYear=2009;
					  break;				
                case "RAFDPIRR1": beginYear=2009;
					  break;
				case "RASNAPR1": beginYear=2009;
					 break;

					/****************
					 * For Form 292B
					 * *************/

				case "SNAP22R1" : beginYear = 2009;
					break;	
				
					
					/****************
						* For CN-FFVP
						* ***************/

				case "CNFFVPFY": beginYear=2008;
					break;
					/****************
					 * For three new CN Programs
				    * ***************/
	
				case "CN-ARTMII": beginYear=2010;
					break;
				case "CN-NSLPE": beginYear=2010;
					break;
				case "CN-DCV": beginYear=2010;
					break;
					/*
					 * CERs 1705,1708,1714,1717
					 * */

				case "CN-DCI": beginYear=2011;
					break;
				case "CN-SFSP":beginYear=2010;
					break;
				case "CNFSMIPSUS":beginYear=2010;
					break;
				case "WICTECHSAM":beginYear=2010;
					break;

				case "CN-TN": beginYear=2010;
					break;

				//FPRS Release 5.12
                //CER 1706, 1707, 1709,1712,1716,1718,1753
				case "CN-FSMI-GE": beginYear=2010;
					break;
				case "CN-FSMI-FS":beginYear=2010;
					break;
				case "TEFAPINFGE":beginYear=2010;
					break;
				case "TEFAPINFRU":beginYear=2010;
					break;
				case "SNAP-HIP":beginYear=2010;
					break;
				case "CN-FSMI": beginYear=2010;
					break;
				case "CN-ARTMI": beginYear=2010;
					break;

				//FPRS Release 5.13
				case "CN-CGP": beginYear=2010;
					break;
				case "CNCACFPCCW":beginYear=2011;
					break;
				case "CN-HFC": beginYear=2010;
					break;
                case "FS-ED-OR": beginYear = 2010;
					break;
				case "FS-CE": beginYear=2010;
					break;
				case "SNAP-IP": beginYear=2010;
					break;

			    //FPRS Release 5.15
				case "CNSFSPSNAP":
				case "CNSFSPHDFB": beginYear=2011;
					break;
				case "CNSFSPWIC":
				case "WICTECHMIS": 
				case "WICTECSTND": beginYear=2010;
					break;
               
             
				//FPRS Release 6.1
				case "SNAP-ED": 

                //FPRS Release 5.20
                case "SNAP-AAFFI": 

                //FPRS Release 5.21

                case "WICBFBO2Y":
                
                /*
                       * FPRS  5.22
                       * */
                case "CNTNNCG":
                case "WICPNRP":
                      beginYear = 2011;
                    break;

                /*
                 * FPRS 5.23
                 */
                case "CNSFSPWICF":
                    beginYear = 2012;
                    break;
                
                //For Form 778/778A
                case "SNAPR1A": beginYear=2012;
                    break;

               /*
                * FPRS 5.25
                */
                case "SNAP-NAC": beginYear = 2012;
                    break;

                case "WIC-NEI": beginYear = 2012;
                    break;


                /*
                * FPRS 5.26
                */
                case "CNHHFKAADM": beginYear = 2012;
                    break;

                case "CNF2SIMPL": beginYear = 2013;
                    break;

                /*
               * FPRS 5.28
               */
                case "CNF2SPLAN": beginYear = 2013;
                    break;

                case "SNAP-FARM": beginYear = 2012;
                    break;

                /*
                 * FPRS 5.29
                 */

                case "SFACPBR": beginYear = 2013;
                    break;

                /*
                 * FPRS 5.31
                 */

                case "SBP": beginYear = 2013;
                    break;
                case "SNAP-PTI": beginYear = 2013;
                    break;

                case "SNFA004R1": beginYear = 2013;
                    break; 

                /*
                 * FPRS 6.2
                 */
                case "CNF2SSUPP": beginYear = 2014;
                    break;
                case "CNF2STEAM": beginYear = 2013;
                    break;
               /*
               FPRS PDCR
                */
                case "WICINF.MIS": beginYear=2013; break;
                case "WICINF.EBT": beginYear=2013; break;
                
				/****************
				 * For Form 798
				 ***************/
				case "SNAR121R3" :
				case "SNAR122R3" :
				case "SNAR124R3" :
				case "SNAR133R2" :
				case "SNFA015R2" :
				case "SNFA016R1" :	beginYear = 2001;
									break;
				/****************
				 * For Form 798A
				 * *************/
				case "SNFA013R4" :	beginYear = 2001;
									break;

                  
                //CR2053 and CR2060

                case "NDBRPTSFA": beginYear = 2013;
                                    break;
                case "NDBRPT742": beginYear = 2014;
                                    break;

                /*
                           * FPRS PDCR 6.6.0.1
                        * */
                case "CNCACFPAUD": beginYear = 2014;
                                    break;
                case "CN-TERR": beginYear = 2014;
                                    break;
                /*
               * FPRS Release 6.7 
               */
                case "CNF2SEVENT": beginYear = 2014;
                                    break;
                case "CNHHFKADEM": beginYear = 2015;
                                    break;
                case "WICSPGMINI": beginYear = 2014;
                                    break;
                case "NDBRPT834": beginYear = 2014;
                                    break;
                /*
              * FPRS Release 6.7.0.1 
              */
                case "CNFSMICMTS": beginYear=2014;
                                    break;
                case "WIC-BFLSC": beginYear=2014;
                                    break;
                /*
             * FPRS Release 6.8.0.3 
             */
                case "SNAPHBHSPI": beginYear = 2015;
                                    break;

                
               /*
                * CR2078 FNS-742 Remark Output Report 
                */
                case "NDBREK742": beginYear = 2014;
                                    break;

                /*
               * CR2113 FNS-583 Output Report (SNAP-9A)
               */
                case "NDBSNAPR9A": beginYear = 2004;
                                    break;
             /*
              * Release 20150227
              */
                case "CNOPSLWPSS": beginYear = 2015;
                                    break;
                case "CNOPSRCPNC": beginYear = 2015;
                                    break;
                case "CNPROSTNRD": beginYear = 2015;
                                    break;
                
                //Release 20180828 CR 2354
                case "CNCACFPMTR": beginYear = 2018;    
                                    break;
                /*
                 * CR2137
                 */
                case "NDBFSPSBPA": beginYear = 2015;
                                    break;
                case "NDBFSPSBPP": beginYear = 2015;
                                    break;
                case "NDBFSPSBPR": beginYear = 2015;
                                    break;


                /*
                 * CR2143
                 */
                case "NDBPRNAP": beginYear = 2014;
                                    break;

                /*
                  * CR2144
                  */
                case "NDBRPT828": beginYear = 2016;
                                    break;

               /*
                * CR2149
                * */
                case "NDBPRNAPA": beginYear = 2014;
                                    break;

                /*
                * CR2156
                * */
                case "NDBPRNAPA1": beginYear = 2014;
                                    break;
                case "NDBPRNAPP1": beginYear = 2014;
                                    break;
                /*
                 * CR2161
                 */
                case "CNFSMIPROS": beginYear = 2015; break;

                /*
                 * CR2168
                 */
                case "NDBRPT683B": beginYear = 2015; break;

                /* CR 2174 */
                //case "CNF2STRAIN": beginYear = 2016; break;
				/****************
				 * For WIC LATEST
				 * *************/
				case "WILATEST" :	
				case "CCLATEST" : 
				case "FSLATEST" :
				case "FSLATEHH" :
				case "SBLATEST" :
				case "SLLATEST" :	
				case "SNAPWEBTAB":	
				case "NSLPWEBTAB":
				case "SBPWEBTAB":
				case "SMPWEBTAB" :
				case "CACFWEBTAB" :	
				case "SFSPWEBTAB" :
				case "NSSCWEBTAB" :	
				case "WICWEBTAB" :
				case "CSFPWEBTAB" :	
				case "FDPIWEBTAB" :	
				case "TEFAWEBTAB" :	
				case "SMRYWEBTAB" :	
									beginYear = 2005;
									break;
					/****************
                     * * For EARS
					 * *************/
				case "EARSR1" :	
				case "EARSR2" : 
				case "EARSR3" :
				case "EARSR4" :
				case "EARSR5" :
				case "EARSR6" :
				case "EARSR7" :
				case "EARSR8" :
				case "EARSR9" :
				case "EARSR10" :    beginYear = 2007;
                                    cutoffYear = 2016;
								    break;
                //CR 2290 for all EARS report
                //For EARS since 759_v201609: 201610
                case "EARSITEM1":
                case "NDBEARSIT2":
                case "NDBEARSIT3":
                case "NDBEARSIT4":
                case "NDBEARSIT5":
                case "NDBEARSIT6":
                                    beginYear = 2017;
                                    break; ;

                //CR 2315: SNAP-R22 for 366BQ: 201610
                case "NDBSNAPR22":                    
                                    beginYear = 2017; 
                                    break;
				case "EARSPM" :
				case "EARSSIAA" :
				case "EARSFACT" :   beginYear = 2008;
                                    cutoffYear = 2016;
					                break;
                case "SNAPKD1P":
                case "SNAPKD1A":
				case "SNAPREPORT":  beginYear=2010;
					                break;
                case "WICMTHLYCY":  beginYear = 2003;
                                    break;
                case "SS2F777SAE":
                                    beginYear = 2011;
                                    break;
                
                //CR 2089

                case "NDBRPT874":   beginYear = 2016; 
                                    break;
                case "SNAR131R2":   beginYear = 1993;
                                    break;
                //CR2294
                case "SNAR143R1": beginYear = 1994;
                                    break;

                //CR2321 Yue
                case "NDBKD2APB":
                case "NDBKD2APR": beginYear = 2015;
                                    break;
                //
                case "NDBRPT640A":
                case "NDBRPT640B": beginYear = 2017;
                                    break;
                
                //CR 2424
                case "KD2BPR":
                case "KD2BPB":    beginYear = 2019;
                                    break;
                //CR 2494
                case "SNAPWEBTABP": beginYear = 2020;
                                    isCSFPSUP = true;
                                    break;
                //CR 2509
                case "NDBFSPSBPRPEBTO": 
                case "NDBFSPSBPRPEBTE": beginYear = 2020;
                                        break;
                //CR 2501
                case "CNSFSPWICF5":
                //CR 2504
                case "PCFCRSAEO":
                case "PCNCRSAEO":
                case "PCNCRRSAA":
                //CR 2505
                case "CNF2STRNKY5":
                //CR 2525
                case "PCNFFASSO":
                //CR 2527
                case "CNSBP":
                                    beginYear = 2021;
                                    break;

                //CR 2539
                case "NDBKD2APBP":
                case "NDBKD2APRP":
                                    beginYear = 2020;
                                    break;

                //CR 2533
                case "CNCCC":
                                    beginYear = 2022;
                                    break;
                //CR 2548
                case "CNF2SRELL":
                                    beginYear = 2022;
                                    break;
                //CR 2563
                case "CNF2SNINST":
                                    beginYear = 2022;
                                    break;

                //CR 2546
                case "SNCT013R2":
                                    beginYear = 2022;
                                    break;

                //CR 2562
                case "WICINF2YR":
                                    beginYear = 2022;
                                    break;

                //CR 2575
                case "PCNANSLPE":
                                    beginYear = 2023;
                                    break;

                //CR 2587
                case "CNOPSEA":
                //CR 2581
                case "PCNCHRA":
                //CR 2582
                case "PCNCHTG":
                //CR 2590
                case "CNSBPEXP":
                //CR 2614
                case "CNPROCUTRA":
                //CR 2632
                case "CNHMISUMMI":
               
                    beginYear = 2023;
                                    break;
                //CR 2620
                case "CNF2SCT":
                //CR 2608
                case "CNTIFCAG":
                //CR 2639
                case "CNOPSS23":
                    beginYear = 2024;
                                    break;

                //CR 2699
                case "DCPR":
                    beginYear = 2015;
                    break;
                default		     :  beginYear = 1989;
								    break;
			}

			//if (context.Cache[cacheName] == null) {
			
			if (reportId.ToUpper() == "SNFA111R1")
				cutoffYear = 2007;
			if (reportId.ToUpper().Equals("FSPA004R1")||reportId.ToUpper().Equals("FSPA004R2"))
				cutoffYear=2009;
			//CER1821 Set CutoffYear=2009
			if(reportId.ToUpper().Equals("SNAR022R1")||reportId.ToUpper().Equals("SNAR023R1"))			
				cutoffYear=2006;
			if(reportId.ToUpper().Equals("CN-DCV")||reportId.ToUpper().Equals("CN-ARTMII")||reportId.ToUpper().Equals("CN-FSMI")||
			   reportId.ToUpper().Equals("CN-FSMI-FS")||reportId.ToUpper().Equals("CN-FSMI-GE")||reportId.ToUpper().Equals("CNFSMIPSUS")||
               reportId.ToUpper().Equals("CN-SFSP") || reportId.ToUpper().Equals("CN-TN") || reportId.ToUpper().Equals("SNAP-IP"))
				cutoffYear=2010;
            if (reportId.ToUpper().Equals("RACNNSLPR1"))
            {
                cutoffYear = 2009;
                cutoffQuarter = 4;
            }
            if (reportId.ToUpper().Equals("RAFDPIRR1"))
            {
                cutoffYear = 2010;
                cutoffQuarter = 4;
            }

            if (reportId.ToUpper().Equals("RAWICCFOOD"))
            {
                cutoffYear = 2010;
                cutoffQuarter = 4;
            }

            if (reportId.ToUpper().Equals("RAWICCNSA"))
            {
                cutoffYear = 2010;
                cutoffQuarter = 4;
            }

            if (reportId.ToUpper().Equals("RAWICEBT"))
                cutoffYear = 2010;

            if (reportId.ToUpper().Equals("RAWICMISC"))
                cutoffYear = 2010;

            if (reportId.ToUpper().Equals("RAWICSAM"))
                cutoffYear = 2010;

            if (reportId.ToUpper().Equals("RASNAPR1"))
            {
                cutoffYear = 2010;
                cutoffQuarter = 4;
            }

            if (reportId.ToUpper().Equals("RATEFAPR1"))
            {
                cutoffYear = 2010;
                cutoffQuarter = 4;
            }

            if (reportId.ToUpper().Equals("FSPSBPS"))
            {
                cutoffYear = 2014;
            }
            if (reportId.ToUpper().Equals("FSPSBRS"))
            {
                cutoffYear = 2014;
            }
            if (reportId.ToUpper().Equals("SNAR141R1"))
            {
                cutoffYear = 2014;
            }
            if (reportId.ToUpper().Equals("SNAR143R1"))
            {
                cutoffYear = 2014;
            }
            if (reportId.ToUpper().Equals("FSPA025R1"))
            {
                cutoffYear = 2016;
            }
            ////Yue: CR 2299 This Canned Report will be cut off till Fiscal Year 2016. From FY2017, it becomes a 5 year program, so a new canned report will be in use.                
            //if (reportId.ToUpper().Equals("SNFA039R1")) 
            //{   
            //    cutoffYear = 2016;
            //}
            if (reportId.ToUpper().Equals("FSPA007R3"))
            {
                cutoffYear = 2009;
            }

            //CR 2677
            if (reportId.ToUpper().Equals("NDBRPT683B"))
            {
                cutoffYear = 2023;
            }

          

            DataSet ds = ui.GetCutOffInfo(reportId);
            if (ds.Tables[0].Rows.Count > 0)
            {
                if (ds.Tables[0].Rows[0].ItemArray.GetValue(0) != DBNull.Value)
                {
                    int cutoffYearandMonth = Convert.ToInt32(ds.Tables[0].Rows[0].ItemArray.GetValue(0).ToString());
                    cutoffMonth = cutoffYearandMonth % 100;
                    cutoffYearandMonth = (cutoffYearandMonth / 100) + ((cutoffMonth > 9) ? 1 : 0);
                    if (cutoffYearandMonth <= cutoffYear)
                    {
                        cutoffYear = cutoffYearandMonth;
                    }
                }
                if (ds.Tables[0].Rows[0].ItemArray.GetValue(1) != DBNull.Value)
                {
                    int BeginYearandMonth = Convert.ToInt32(ds.Tables[0].Rows[0].ItemArray.GetValue(1).ToString());
                    int BeginMonth = BeginYearandMonth % 100;
                    BeginYearandMonth = (BeginYearandMonth / 100) + ((BeginMonth > 9) ? 1 : 0);
                    beginYear = BeginYearandMonth;
                }
            }
	


		StringBuilder s = new StringBuilder();
			s.Append("t0 = new node(\"Time\", 1, 1);\n");
			
		    if ((reportId.ToUpper()=="RATEFAPR1"))
				{				
					for (int year = cutoffYear; year >= beginYear; year--) 
					{
						s.Append("t" + year.ToString() + " = t0.appendNode(new node(\"" + year.ToString() + "\",");
						//s.Append((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? "4," : "2,");
						if ((timeType.IndexOf("Q") < 0) && (timeType.IndexOf("M") < 0) &&
							(timeType.IndexOf("1") < 0) && (timeType.IndexOf("2") < 0) &&
							(timeType.IndexOf("3") < 0) && (timeType.IndexOf("4") < 0) &&
							(timeType.IndexOf("5") < 0) && (timeType.IndexOf("6") < 0) &&
							(timeType.IndexOf("7") < 0) && (timeType.IndexOf("8") < 0) &&
							(timeType.IndexOf("9") < 0) && (timeType.IndexOf("O") < 0) &&
							(timeType.IndexOf("N") < 0) && (timeType.IndexOf("D") < 0))
							s.Append("4,");
						else
							s.Append("2,");
						s.Append("0,"); 
						s.Append((timeType.IndexOf("Y") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
						s.Append("\"" + year.ToString() + "\"));\n");

						//if (timeType.IndexOf("Q") >= 0 || timeType.IndexOf("M") >= 0) {
						if (timeType.IndexOf("Q") >= 0) 
						{
							for (int quarter = 1; quarter <= 4; quarter++) 
							{
								if (year == cutoffYear && quarter > cutoffQuarter) break;
								if(year==beginYear && (quarter==1 ||quarter==2)) continue;
								s.Append("t" + year.ToString() + "Q" + quarter.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q" + quarter.ToString() + "\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q" + quarter.ToString() + "\"));\n");							
							}
						}
					}
				}
			else if ((reportId.ToUpper()=="RAFDPIRR1" ) || (reportId.ToUpper()=="RACNNSLPR1" ) )
			{				
				for (int year = cutoffYear; year >= beginYear; year--) 
				{
					s.Append("t" + year.ToString() + " = t0.appendNode(new node(\"" + year.ToString() + "\",");
					//s.Append((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? "4," : "2,");
					if ((timeType.IndexOf("Q") < 0) && (timeType.IndexOf("M") < 0) &&
						(timeType.IndexOf("1") < 0) && (timeType.IndexOf("2") < 0) &&
						(timeType.IndexOf("3") < 0) && (timeType.IndexOf("4") < 0) &&
						(timeType.IndexOf("5") < 0) && (timeType.IndexOf("6") < 0) &&
						(timeType.IndexOf("7") < 0) && (timeType.IndexOf("8") < 0) &&
						(timeType.IndexOf("9") < 0) && (timeType.IndexOf("O") < 0) &&
						(timeType.IndexOf("N") < 0) && (timeType.IndexOf("D") < 0))
						s.Append("4,");
					else
						s.Append("2,");
					s.Append("0,"); 
					s.Append((timeType.IndexOf("Y") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
					s.Append("\"" + year.ToString() + "\"));\n");

					//if (timeType.IndexOf("Q") >= 0 || timeType.IndexOf("M") >= 0) {
					if (timeType.IndexOf("Q") >= 0) 
					{
						for (int quarter = 1; quarter <= 4; quarter++) 
						{
							if (year == cutoffYear && quarter > cutoffQuarter) break;
							if(year==beginYear && (quarter==1 ||quarter==2)) continue;
							s.Append("t" + year.ToString() + "Q" + quarter.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q" + quarter.ToString() + "\",");
							s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
							s.Append("0,");
							s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
							s.Append("\"" + year.ToString() + "Q" + quarter.ToString() + "\"));\n");
							if (quarter == 4)
							{

								s.Append("t" + year.ToString() + "Q5 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q5\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q5\"));\n");
								//
								s.Append("t" + year.ToString() + "Q6 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q6\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q6\"));\n");
								//
								s.Append("t" + year.ToString() + "Q7 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q7\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q7\"));\n");
								//
								s.Append("t" + year.ToString() + "Q8 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q8\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q8\"));\n");															
							}
						}
					}
				}
			}
			else if (reportId.ToUpper()=="RAWICEBT" ||reportId.ToUpper()=="RAWICCNSA" || reportId.ToUpper()== "RAWICCFOOD"||
				reportId.ToUpper()=="RAWICSAM" || reportId.ToUpper()== "RAWICMISC" ||reportId.ToUpper()== "CN-ARTMII" ||reportId.ToUpper()== "CN-DCV" ||reportId.ToUpper()== "CN-NSLPE" ||
				reportId.ToUpper()== "CN-DCI"||reportId.ToUpper()== "WICTECHSAM"||reportId.ToUpper()== "CN-SFSP"||reportId.ToUpper()== "CNFSMIPSUS" ||reportId.ToUpper()=="CN-TN" ||
				reportId.ToUpper()== "CN-FSMI-GE"||reportId.ToUpper()== "CN-FSMI-FS"||reportId.ToUpper()== "TEFAPINFGE"||reportId.ToUpper()== "SNAP-HIP" ||reportId.ToUpper()=="CN-FSMI" || 
				reportId.ToUpper()== "CN-ARTMI" ||reportId.ToUpper()== "TEFAPINFRU"||reportId.ToUpper()== "CNCACFPCCW"||reportId.ToUpper()== "CN-CGP"||reportId.ToUpper()== "CN-HFC"||
                reportId.ToUpper() == "FS-ED-OR" || reportId.ToUpper() == "FS-CE" || reportId.ToUpper() == "SNAP-IP" || reportId.ToUpper() == "CNSFSPSNAP" || reportId.ToUpper() == "CNSFSPHDFB" ||
                reportId.ToUpper() == "CNSFSPWIC" || reportId.ToUpper() == "WICTECHMIS" || reportId.ToUpper() == "WICTECSTND" || reportId.ToUpper() == "SNAP-AAFFI" ||
                reportId.ToUpper() == "SNAP-NAC" || reportId.ToUpper() == "WIC-NEI" || reportId == "CNF2SPLAN" || reportId == "FDPNE-2YR" || reportId == "SNAP-PTI" || reportId == "SBP" ||
                reportId == "CNF2SSUPP" || reportId == "CNF2STEAM" || 
                reportId == "WICINF.MIS" || reportId == "WICINF.EBT" || reportId == "CN-NSLPE2" || reportId == "SNAPHBHSPI" || reportId == "SNFA020R1"
                //CR 2223, 2224, 2225
                || reportId.ToUpper()== "CN-ICN" || reportId.ToUpper()== "CN-ICN-FS" || reportId.ToUpper()== "CN-ICN-GE"
                //CR 2263, 2237, 2238
                || reportId.ToUpper() == "WICTECHADM" || reportId.ToUpper() == "WICEBTPLAN" || reportId.ToUpper() == "WICEBTIMPL"
                //CR 2406
                //|| reportId.ToUpper() == "CN-ALLIED"|| reportId.ToUpper() == "CN-SFSP-RDEM"|| reportId.ToUpper() == "CN-TN-INNOV"|| reportId.ToUpper() == "CN-TN-ESTAR"
                )
			{
				for (int year = cutoffYear; year >= beginYear; year--) 
				{
					s.Append("t" + year.ToString() + " = t0.appendNode(new node(\"" + year.ToString() + "\",");
					//s.Append((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? "4," : "2,");
					if ((timeType.IndexOf("Q") < 0) && (timeType.IndexOf("M") < 0) &&
						(timeType.IndexOf("1") < 0) && (timeType.IndexOf("2") < 0) &&
						(timeType.IndexOf("3") < 0) && (timeType.IndexOf("4") < 0) &&
						(timeType.IndexOf("5") < 0) && (timeType.IndexOf("6") < 0) &&
						(timeType.IndexOf("7") < 0) && (timeType.IndexOf("8") < 0) &&
						(timeType.IndexOf("9") < 0) && (timeType.IndexOf("O") < 0) &&
						(timeType.IndexOf("N") < 0) && (timeType.IndexOf("D") < 0))
						s.Append("4,");
					else
						s.Append("2,");
					s.Append("0,"); 
					s.Append((timeType.IndexOf("Y") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
					s.Append("\"" + year.ToString() + "\"));\n");

					//if (timeType.IndexOf("Q") >= 0 || timeType.IndexOf("M") >= 0) {
					if (timeType.IndexOf("Q") >= 0) 
					{
						for (int quarter = 1; quarter <= 4; quarter++) 
						{
							if (year == cutoffYear && quarter > cutoffQuarter) break;
							if(year==beginYear && (quarter==1 ||quarter==2)) continue;
							s.Append("t" + year.ToString() + "Q" + quarter.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q" + quarter.ToString() + "\",");
							s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
							s.Append("0,");
							s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
							s.Append("\"" + year.ToString() + "Q" + quarter.ToString() + "\"));\n");							
						}
					}
				}
			}
			else 
			{
				for (int year = cutoffYear; year >= beginYear; year--) 
				{
					s.Append("t" + year.ToString() + " = t0.appendNode(new node(\"" + year.ToString() + "\",");
					//s.Append((timeType.IndexOf("Q") < 0 && timeType.IndexOf("M") < 0) ? "4," : "2,");
					if ((timeType.IndexOf("Q") < 0) && (timeType.IndexOf("M") < 0) &&
						(timeType.IndexOf("1") < 0) && (timeType.IndexOf("2") < 0) &&
						(timeType.IndexOf("3") < 0) && (timeType.IndexOf("4") < 0) &&
						(timeType.IndexOf("5") < 0) && (timeType.IndexOf("6") < 0) &&
						(timeType.IndexOf("7") < 0) && (timeType.IndexOf("8") < 0) &&
						(timeType.IndexOf("9") < 0) && (timeType.IndexOf("O") < 0) &&
						(timeType.IndexOf("N") < 0) && (timeType.IndexOf("D") < 0))
						s.Append("4,");
					else
						s.Append("2,");
					s.Append("0,"); 
					s.Append((timeType.IndexOf("Y") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
					s.Append("\"" + year.ToString() + "\"));\n");

					//if (timeType.IndexOf("Q") >= 0 || timeType.IndexOf("M") >= 0) {
					if (timeType.IndexOf("Q") >= 0) 
					{
						for (int quarter = 1; quarter <= 4; quarter++) 
						{
							if (year == cutoffYear && quarter > cutoffQuarter) break;
							s.Append("t" + year.ToString() + "Q" + quarter.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q" + quarter.ToString() + "\",");
							s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
							s.Append("0,");
							s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
							s.Append("\"" + year.ToString() + "Q" + quarter.ToString() + "\"));\n");

							if (timeType.IndexOf("M") >= 0) 
							{
								for (int month = 1; month <= 3; month++) 
								{
									if ((year == cutoffYear) && (quarter == cutoffQuarter) &&  (month > cutoffMonthOfQuarter)) break;
									DateTime dt = GetCalendarDateTime(year, quarter, month);
									s.Append("t" + year.ToString() + month.ToString() + " = t" + year.ToString() + "Q" + quarter.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
									s.Append("4,");
									s.Append("1,");
									s.Append("\"" + TREE_TARGET_TIME + "\",");
									s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
								}
							}

							//						if ((quarter == 4) && 
							//							((report.Name == "FSFA001R1") || (report.Name == "SNFA039R1")|| (report.Name == "SNFA003R1"))
							//						   )
							if ((quarter == 4) && ((report.Name == "SNAP-R1") || (report.Name == "SNAP-R1A") || (report.Name == "RA-SNAP-R1")|| (report.Name == "SNFA039R1")|| (report.Name == "SNFA003R1")||(report.Name=="SNFA004R1")))
							{
								s.Append("t" + year.ToString() + "QF = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " QF\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "QF\"));\n");
							}

							if (quarter == 4 && (report.Name == "SNFA001R1"))
							{
								s.Append("t" + year.ToString() + "Q5 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q5\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q5\"));\n");
								//
								s.Append("t" + year.ToString() + "Q6 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q6\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q6\"));\n");
								//
								s.Append("t" + year.ToString() + "Q7 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q7\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q7\"));\n");
								//
								s.Append("t" + year.ToString() + "Q8 = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " Q8\",");
								s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
								s.Append("0,");
								s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
								s.Append("\"" + year.ToString() + "Q8\"));\n");
								//
								if (report.Name.ToUpper().Equals("SNFA001R1"))
								{
									s.Append("t" + year.ToString() + "QF = t" + year.ToString() + ".appendNode(new node(\"" + year.ToString() + " QF\",");
									s.Append(timeType.IndexOf("M") < 0 ? "4," : "2,");
									s.Append("0,");
									s.Append((timeType.IndexOf("Q") >= 0) ? "\"" + TREE_TARGET_TIME + "\"," : "null,");
									s.Append("\"" + year.ToString() + "QF\"));\n");
								}
							}
						}
					} 
					else if (timeType.IndexOf("M") >= 0) 
					{
					
						for (int month = 1; month <= 12; month++) 
						{
							if ((year == cutoffYear) && (month > cutoffMonthOfYear)) 
								break;
							else if ((isCSFPSUP) && (year == 2006) && (month < 10))
							{
								/* CSFP-SUP program begins July, 2006 */
								continue;
							}
                            else if ((isCSFPSUP) && (year == 2020) && (month < 6))
                            {
                                /* CR 2494 SNAP Web Tavle -PEBT begins March 2020 */
                                continue;
                            }
                            DateTime dt = GetCalendarDateTime(year, month);
							s.Append("t" + year.ToString() + month.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
							s.Append("4,");
							s.Append("1,");
							s.Append("\"" + TREE_TARGET_TIME + "\",");
							s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
						}
					}
					else
					{
						int month;
						DateTime dt; 

						if (timeType.IndexOf("O") >= 0)
						{	// October
							dt = new DateTime(year-1, 10, 1);
							if (Convert.ToInt32(dt.ToString("yyyyMM")) < cutoff)
							{
								s.Append("t" + year.ToString() + "10 = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
								s.Append("4,");
								s.Append("1,");
								s.Append("\"" + TREE_TARGET_TIME + "\",");
								s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
							}
						}
						if (timeType.IndexOf("N") >= 0)
						{	// November
							dt = new DateTime(year-1, 11, 1);
							if (Convert.ToInt32(dt.ToString("yyyyMM")) < cutoff)
							{
								s.Append("t" + year.ToString() + "11 = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
								s.Append("4,");
								s.Append("1,");
								s.Append("\"" + TREE_TARGET_TIME + "\",");
								s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
							}
						}
						if (timeType.IndexOf("D") >= 0)
						{	// December
							dt = new DateTime(year-1, 12, 1);
							if (Convert.ToInt32(dt.ToString("yyyyMM")) < cutoff)
							{
								s.Append("t" + year.ToString() + "12 = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
								s.Append("4,");
								s.Append("1,");
								s.Append("\"" + TREE_TARGET_TIME + "\",");
								s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
							}
						}
						for (month = 1; month <= 9; month++)
						{
							if ((timeType.IndexOf(month.ToString()) >= 0) && (Convert.ToInt32(year.ToString()+month.ToString()) <= cutoff))
							{
								dt = new DateTime(year, month, 1);
								s.Append("t" + year.ToString() + month.ToString() + " = t" + year.ToString() + ".appendNode(new node(\"" + dt.ToString("MMMM yyyy") + "\",");
								s.Append("4,");
								s.Append("1,");
								s.Append("\"" + TREE_TARGET_TIME + "\",");
								s.Append("\"" + dt.ToString("yyyyMM") + "\"));\n");
							}
						}
					}
				}
			}
			s.Append("var treeTime = new treeView(); treeTime.topNode = t0; treeTime.div = \"treeTime\"; treeTime.target = \"tableTime\"; treeTime.drawTree();");
			//context.Cache[cacheName] = s.ToString();
			//}
			//return (string)context.Cache[cacheName];
            return (string)s.ToString();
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


		private string GetElementTree() 
		{
			string cacheName = CACHE_ELEMENTTREE_PROGRAM;
			//if (context.Cache[cacheName] == null) {
				
			StringBuilder s = new StringBuilder();
			s.Append("e0 = new node(\"Element\", 1, 1);\n");

			string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
			DataSet ds = ui.GetElement(databaseName);			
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
			s.Append("var treeElement = new treeView(); treeElement.topNode = e0; treeElement.div = \"treeElement\"; treeElement.target = \"tableElement\"; treeElement.drawTree();");
			context.Cache[cacheName] = s.ToString();

			//}
			return (string)context.Cache[cacheName];
		}

		private string GetElementTreeByProgram() 
		{
			string cacheName = CACHE_ELEMENTTREE_PROGRAM;
			//if (context.Cache[cacheName] == null) {
				
			StringBuilder s = new StringBuilder();
			s.Append("e0 = new node(\"Element\", 1, 1);\n");

			DataSet ds = ui.GetProgramList();
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) 
			{
				s.Append("e" + dr["ProgramId"].ToString().Replace(".", "") + " = e0.appendNode(new node(\"" + dr["Display"] + "\",");
				s.Append("2,");
				s.Append("0,");
				//s.Append("\"" + TREE_TARGET_ELEMENT + "\",");
				s.Append("\"\",");
				s.Append("\"" + dr["ProgramId"] + "\"));\n");
			}
			s.Append("var treeElement = new treeView(); treeElement.topNode = e0; treeElement.div = \"treeElement\"; treeElement.target = \"tableElement\"; treeElement.drawTree();");
			context.Cache[cacheName] = s.ToString();

			//}
			return (string)context.Cache[cacheName];
		}

		private string GetElementTreeByForm() 
		{
			string cacheName = CACHE_ELEMENTTREE_FORM;
			//if (context.Cache[cacheName] == null) {
				
			StringBuilder s = new StringBuilder();
			s.Append("f0 = new node(\"Element\", 1, 1);\n");

			DataSet ds = ui.GetFormList();
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) 
			{
				s.Append("f" + dr["FormId"].ToString().Replace("-", "") + " = f0.appendNode(new node(\"" + dr["Display"] + "\",");
				s.Append("2,");
				s.Append("0,");
				//s.Append("\"" + TREE_TARGET_ELEMENT + "\",");
				s.Append("\"\",");
				s.Append("\"F" + dr["FormId"] + "\"));\n");
			}
			s.Append("var treeElementForm = new treeView(); treeElementForm.topNode = f0; treeElementForm.div = \"treeElementForm\"; treeElementForm.target = \"tableElement\"; treeElementForm.drawTree();");
			context.Cache[cacheName] = s.ToString();

			//}
			return (string)context.Cache[cacheName];
		}

		private string GetProjectTree(string projectType) 
		{
			string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
			string cacheName;
			if ((reportId.Substring(0,3).ToUpper() == "FSF") ||
				(reportId.Substring(0,3).ToUpper() == "FSP"))
				cacheName = CACHE_PROJECTTREE + "FSP" + projectType;
			else
				cacheName = CACHE_PROJECTTREE + "SNP" + projectType;

//			if (context.Cache[cacheName] == null) 
//			{
				StringBuilder s = new StringBuilder();

				s.Append("bp0 = new node(\"ALL\",");
				s.Append("1,"); //folderType
				s.Append("1,"); //Open Or Closed
				s.Append((projectType.IndexOf("A") >= 0) ? "\"" + TREE_TARGET_PROJECT + "\"," : "null,"); //Url
				s.Append("\"ALL\");\n");

				if (projectType.IndexOf("B") >= 0 || projectType.IndexOf("P") >= 0) 
				{
					DataSet ds = null;
					if ((reportId.Substring(0,3).ToUpper() == "FSF") ||
						(reportId.Substring(0,3).ToUpper() == "FSP"))
//						ds = ui.GetFSPProject();
					{
						if ((reportId.IndexOf("FSFA007R1") >= 0) ||
							(reportId.IndexOf("FSFA001R1") >= 0) ||
							(reportId.IndexOf("FSFA012R1") >= 0) ||
							(reportId.IndexOf("FSPA025R1") >= 0) ||
							(reportId.IndexOf("FSPA010R1") >= 0))
							ds = ui.GetFSPProject(true);
						else
							ds = ui.GetFSPProject(false);
					}
					else if (reportId.ToUpper() == "SNFA038LR1")
						ds = ui.GetSNPProject();
					else if (reportId.ToUpper() == "SNFA038LR2")
						ds = ui.GetWICINFSAMProject();
						//CER 1585- WIC RA
					else if (reportId.ToUpper() == "RAWICEBT")
						ds = ui.GetSNPProject();
					else if (reportId.ToUpper() == "SNPA101R1")
						ds = ui.GetSNPA101R1Project();
					else if (reportId.ToUpper() == "RASNAPR1")
						ds = ui.GetFSPProject(true);
                    else if (reportId.ToUpper() == "SNAPR1A")
						ds = ui.GetSNAPR1AProject();

					DataTable dt = ds.Tables[0];
					foreach (DataRow dr in dt.Rows) 
					{
						if (dr["Id"].ToString() != "0") 
						{
							if ((dr["ProjectType"].ToString() == "M") ||
								(dr["ProjectType"].ToString() == "B"))
							{
								//s.Append("bpB" + dr["Id"].ToString().Replace("-", "_") + " = bp" + dr["ParentId"] + ".appendNode(new node(\"" + dr["Description"] + "\",");
								s.Append("bp" + dr["Id"].ToString().Replace("-", "_") + " = bp" + dr["ParentId"] + ".appendNode(new node(\"" + ConvertDisplay.SwitchDisplay(dr["Description"].ToString(), 0, "ProgramId") + "\",");
								//s.Append((projectType.IndexOf("P") < 0) ? "4," : "2,");
								s.Append("2,");
								s.Append("0,");
								//s.Append((projectType.IndexOf("B") >= 0) ? "\"" + TREE_TARGET_PROJECT + "\"," : "null,"); //Url
								s.Append("null,");
								s.Append("\"" + dr["Id"] + "\"));\n");
							} 
							else 
							{
								//s.Append("bp" + dr["Id"].ToString().Replace(".", "") + " = bpB" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + dr["Description"] + "\",");
//								s.Append("bp" + dr["Id"].ToString().Replace(".", "") + " = bp" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + ConvertDisplay.SwitchDisplay(dr["Description"].ToString(), 0, "ProgramId") + "\",");

								if (dr["Id"].ToString() != "SNAP-OP")
									s.Append("bp" + dr["Id"].ToString().Replace(".", "") + " = bp" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + ConvertDisplay.SwitchDisplay(dr["Description"].ToString(), 0, "ProgramId") + "\",");
								else
									s.Append("bp" + dr["Id"].ToString().Replace("-", "") + " = bp" + dr["ParentId"].ToString().Replace("-", "_") + ".appendNode(new node(\"" + ConvertDisplay.SwitchDisplay(dr["Description"].ToString(), 0, "ProgramId") + "\",");

								//s.Append(locationType.IndexOf("A") < 0 ? "4," : "2,");
								s.Append("4,");
								s.Append("0,");
								s.Append((projectType.IndexOf("P") >= 0) ? "\"" + TREE_TARGET_PROJECT + "\"," : "null,"); //Url
								s.Append("\"" + dr["Id"] + "\"));\n");
							}
						}
					}
				}
				s.Append("var treeProject = new treeView(); treeProject.topNode = bp0; treeProject.div = \"treeProject\"; treeProject.target = \"tableProject\"; treeProject.drawTree();");
				context.Cache[cacheName] = s.ToString();
//			}
			return (string)context.Cache[cacheName];
		}
       

        private bool IsSSRSReport(string reportId)
        {
            return (reportId == "ITOINVENT" || reportId == "SUBMSTATUS" || reportId == "SSRS640A" || reportId == "SSRS640B") ;
        }
	}
}
