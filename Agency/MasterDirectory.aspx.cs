/*
 * MasterDirectory
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Agency/MasterDirectory.aspx.cs 2     6/03/13 3:05p Jshi $
 */

using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.Common;


namespace Ndb8.Web.Agency
{
	/// <summary>
	/// Summary description for MasterDirectory.
	/// </summary>
	public partial class MasterDirectory : PageBase
	{
		protected const int DATA_ROW_START = 6;
		protected const int DATA_ROW_START_BY_PROGRAM = 4;
		protected const int DATA_COL_START = 1;
		protected const int HEADING_COLS = 3;
		//protected const string FOOTER_PAGE = @"&""Arial""&C&08Page &P";
        protected const string FOOTER_PAGE = @"&""Arial""&06Page &P of &N";
		protected const double RIGHT_MARGIN = 0.25;
		protected const double BOTTOM_MARGIN = 0.5;
		protected const double FOOTER_MARGIN = 0.25;

		protected System.Web.UI.WebControls.Button buttonReprot;

		protected Ndb8.Web.TabMenu TabMenu;

		SAFont myFont;
		SAStyle headingStyle, headingStyleLeft, headingStyleRight;
		SAStyle textStyle, textStyleCenter;
		SAExcelApplicationClass xlw;

		int regionId;
		int stateId;
		string fiscalYear;
		string reportDate, reportTime;
		string tabName;
		
		Lookup lookup= new Lookup();
		AgencyReport agencyReport= new AgencyReport();
		
		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) 
			{
				tabName = (Request.QueryString["tab"] == null) ? "SUBMISSION" : Request.QueryString["tab"].ToUpper();
				if (tabName == "FORMVIEW")
					TabMenu.TabId = 3;
				else if (tabName == "CANNEDREPORTS")
					TabMenu.TabId = 6;
					// Added by Francis on Dec.17,2007 for CER1454
				else if (tabName == "SNPMDBYPROGRAM")
					TabMenu.TabId = 6;

				if (!IsPostBack) 
				{
					ArrayList programType = new ArrayList();
					programType.Add("State Agency");
					programType.Add("Local Agency");
					programTypeList.DataSource = programType;
					programTypeList.DataBind();

					int yearStart, yearEnd;
					lookup.GetAgencyReportPeriod(out yearStart, out yearEnd);
					ArrayList reportYears = new ArrayList();
					
					for (int i = yearEnd; i >= yearStart; i--) 
					{
						reportYears.Add(i.ToString());
					}
					fiscalYearList.DataSource = reportYears;
					fiscalYearList.DataBind();
					
					regionList.DataSource = lookup.GetRegionListWithAll();
					regionList.DataTextField = "Display";
					regionList.DataValueField = "RegionId";
					regionList.DataBind();

					UpdateState();
					UpdateReportPointList();

					if (tabName == "CANNEDREPORTS")
					{
						RadioFSP.Checked = true;
						reportPointList.Enabled = true;
						RadioSNP.Visible = false;
						lblAgencyType.Visible = false;
						programTypeList.Visible = false;
					}
						// Added by Francis on Dec.17,2007 for CER1454
						/*else if (tabName == "SNPMDBYPROGRAM")
						{
							RadioFSP.Visible = false;
							RadioSNP.Checked = true;
							reportPointList.Visible = false;
							lblReportType.Visible = false;
							programTypeList.Enabled = true;
							buttonReport.Enabled = true;	
						}*/
					else
					{
						reportPointList.Enabled = false;
						programTypeList.Enabled = false;
						buttonReport.Enabled = false;	
					}
				} 
				else
				{
					if(RadioFSP.Checked || RadioSNP.Checked)
					{
						buttonReport.Enabled = true;
					}
					
				}
				
			}
		}

		private void UpdateReportPointList()
		{
			if (ListType.SelectedValue=="ByProgram")
			{	
				reportPointList.Items.Clear();
				reportPointList.Items.Add(new ListItem("State Agency","SA"));	
				if (fiscalYearList.Items[0].ToString().Equals("All"))
					fiscalYearList.Items.Remove("All");	
			}
			else 
			{
				reportPointList.DataSource = lookup.GetReportPointList();
				reportPointList.DataTextField = "DescriptInfo";
				reportPointList.DataValueField = "AgencyTypeId";
				reportPointList.DataBind();
				if (RadioFSP.Checked&&!fiscalYearList.Items[0].ToString().Equals("All"))
				{
					fiscalYearList.Items.Insert(0,"All");
					fiscalYearList.SelectedIndex = 0;
				}
								
			}

		}

		private void UpdateState() 
		{
			string regionId = regionList.SelectedItem.Value;

			stateList.DataSource = lookup.GetStateListWithAll(Convert.ToInt32(regionId));
			stateList.DataTextField = "Display";
			stateList.DataValueField = "StateId";
			stateList.DataBind();
		}

		protected void regionList_SelectedIndexChanged(object sender, System.EventArgs e) 
		{
			UpdateState();
		}	

		protected void OnCheckedChanged(object sender, System.EventArgs e) 
		{
			if(RadioFSP.Checked)
			{
				programTypeList.Enabled = false;
				reportPointList.Enabled = true;
				if (ListType.SelectedValue=="ByState")
				{
					fiscalYearList.Items.Insert(0,"All");
					fiscalYearList.SelectedIndex = 0;
				}
                
			}
			else if(RadioSNP.Checked)
			{
				programTypeList.Enabled = true;
				reportPointList.Enabled = false;
				if (fiscalYearList.Items[0].ToString().Equals("All"))
					fiscalYearList.Items.Remove("All");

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

		private void GetCSFPReport()
		{
			DataTable dtState = agencyReport.GetStates(regionId, stateId);
			string reportTypeDesc = programTypeList.SelectedItem.Text.ToString().ToUpper();

			int tabIndex = 1;
			SAWorksheet sheet;
			SARange range;
			SARange rangeLeft, rangeRight, rangeCenter;
			DataSet ds;
			int colCtrl, row, col;
			int stateCode = 0;
			DataTable dt;

			foreach (DataRow drState in dtState.Rows) 
			{
				stateCode = Convert.ToInt32(drState["StateId"]);
				ds = agencyReport.GetAgency(AgencyReport.CSFP, stateCode, fiscalYear);
				dt = ds.Tables[0];
				DateTime dNow = DateTimeConversion.UTCConversion.ConvertUTCToEST();
				if(dt.Rows.Count != 0)
				{
					sheet = xlw.Worksheets[tabIndex];
					sheet.Name = drState["ShortName"].ToString();
					SetupPage(AgencyReport.CSFP, sheet);
		
					colCtrl = 3;
					row = DATA_ROW_START;
					col = DATA_COL_START;

					sheet.Cells.MergeCells(1,1,1,3);
					sheet.Cells[1,1].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,1].Style = headingStyle;
					sheet.Cells[2,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[2,2].Value = "CSFP LOCAL AGENCY DIRECTORY";
					sheet.Cells[2,3].Value = reportDate;
					sheet.Cells[3,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[3,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[3,3].Value = reportTime;
				
					rangeLeft = sheet.Cells.get_Range(2, 1, 3, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeRight = sheet.Cells.get_Range(2, 3, 3, 1);
					rangeRight.Style = headingStyleRight;
					rangeCenter = sheet.Cells.get_Range(2, 2, 3, 1);
					rangeCenter.Style = headingStyle;

					foreach (DataRow dr in dt.Rows) 
					{
						sheet.Cells[row, col].Style.Number = 49;
						sheet.Cells[row, col].Value = dr["AgencyCode"].ToString() + "\n" 
							+ dr["Name"].ToString() + "\n"
							+ dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col].Value	+= "\n" + dr["Address4"].ToString();
						sheet.Cells[row, col].Value	+= "\n" + dr["CityStateZip"].ToString(); 
						sheet.Cells[row, col].Value	+= "\n" + dr["Phone"].ToString(); 
					

						col++;
						if(col > colCtrl)
						{
							row++;
							col = 1;
						}			
					}

					range = sheet.Cells.get_Range(DATA_ROW_START, DATA_COL_START, dt.Rows.Count/3+1, 3);
					range.Style = textStyle;
					range.RowHeight = 85;
					range.ColumnWidth = 30;

					tabIndex++;
					if(tabIndex > dtState.Rows.Count)
						break;
				}
			}

			GetUSSummaryReport(AgencyReport.CSFP, reportTypeDesc, tabIndex);

			Outputreport();
		}

		private void GetSNPReport()
		{
			DataTable dtState = agencyReport.GetStates(regionId, stateId);
			string reportTypeDesc = programTypeList.SelectedItem.Text.ToString().ToUpper();

			int tabIndex = 1;
			SAWorksheet sheet;
			SARange rangeData, rangeStateCode, rangeDA, rangeAddress, rangeProgram, rangeStart, rangeEnd;
			SARange rangeLeft, rangeCenter, rangeRight, rangeColHeading;
			DataSet ds;
			int row, col, dataRows, rowBase;
			int stateCode = 0;
			DataTable dt;
			string newAgencyId = "";
			string oldAgencyId = "";
            /*
			 bFirst is useless so comment it to avoid warning 
			 commented by SZheng  
			//bool bFirst;
			*/
			
			foreach (DataRow drState in dtState.Rows) 
			{
				stateCode = Convert.ToInt32(drState["StateId"]);
				ds = agencyReport.GetAgency(AgencyReport.SNP, stateCode, fiscalYear);
				dt = ds.Tables[0];
				DateTime dNow = DateTimeConversion.UTCConversion.ConvertUTCToEST();

				if(dt.Rows.Count != 0)
				{
					sheet = xlw.Worksheets[tabIndex];
					sheet.Name = drState["ShortName"].ToString();
					SetupPage(AgencyReport.SNP, sheet);
		
					row = DATA_ROW_START + 1;
					col = DATA_COL_START;
					dataRows = 0;
					/*
			         bFirst is useless so comment it to avoid warning 
			         commented by SZheng  		
					//bFirst = true;
					*/

					/*
					sheet.Cells.MergeCells(1,1,1,6);
					sheet.Cells[1,1].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells[2,3].Value = "ORGANIZATIONAL UNIT MAINTENANCE";
					sheet.Cells.MergeCells(2,1,1,2);
					sheet.Cells.MergeCells(2,3,1,2);
					sheet.Cells.MergeCells(2,5,1,2);
					
					sheet.Cells[3,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[3,3].Value = "AGENCY MASTER DIRECTORY";
					sheet.Cells[3,5].Value = reportDate;
					sheet.Cells.MergeCells(3,1,1,2);
					sheet.Cells.MergeCells(3,3,1,2);
					sheet.Cells.MergeCells(3,5,1,2);

					sheet.Cells[4,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[4,3].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,5].Value = reportTime;
					sheet.Cells.MergeCells(4,1,1,2);
					sheet.Cells.MergeCells(4,3,1,2);
					sheet.Cells.MergeCells(4,5,1,2);

					sheet.Cells[6,1].Value = "AGENCY CODE/DUNS Number";
					sheet.Cells[6,2].Value = "DA CODE";
					sheet.Cells[6,3].Value = "NAME AND ADDRESS";
					sheet.Cells[6,4].Value = "PROGRAM";
					sheet.Cells[6,5].Value = "START";
					sheet.Cells[6,6].Value = "END";

					rangeLeft = sheet.Cells.get_Range(2, 1, 3, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeCenter = sheet.Cells.get_Range(2, 3, 3, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 5, 3, 1);
					rangeRight.Style = headingStyleLeft;
					rangeColHeading = sheet.Cells.get_Range(6, 1, 1, 6);
					rangeColHeading.Style = headingStyle;
					*/
					//CER1503 Francis added new column for DUNS Number, replacing the above code by the follows:
					sheet.Cells.MergeCells(1,1,1,7);
					sheet.Cells[1,1].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells[2,3].Value = "ORGANIZATIONAL UNIT MAINTENANCE";
					sheet.Cells.MergeCells(2,1,1,2);
					sheet.Cells.MergeCells(2,3,1,3);
					sheet.Cells.MergeCells(2,6,1,2);
					
					sheet.Cells[3,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[3,3].Value = "AGENCY MASTER DIRECTORY";
					sheet.Cells[3,6].Value = reportDate;
					sheet.Cells.MergeCells(3,1,1,2);
					sheet.Cells.MergeCells(3,3,1,3);
					sheet.Cells.MergeCells(3,6,1,2);

					sheet.Cells[4,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[4,3].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,6].Value = reportTime;
					sheet.Cells.MergeCells(4,1,1,2);
					sheet.Cells.MergeCells(4,3,1,3);
					sheet.Cells.MergeCells(4,6,1,2);

					sheet.Cells[6,1].Value = "AGENCY CODE";

					//sheet.Cells[6,2].Value = "DUNS Number";CR 2540
                    sheet.Cells[6, 2].Value = "UEI Number";
                    sheet.Cells[6,3].Value = "DA CODE";
					sheet.Cells[6,4].Value = "NAME AND ADDRESS";
					sheet.Cells[6,5].Value = "PROGRAM";
					sheet.Cells[6,6].Value = "START";
					sheet.Cells[6,7].Value = "END";

					rangeLeft = sheet.Cells.get_Range(2, 1, 3, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeCenter = sheet.Cells.get_Range(2, 3, 3, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 6, 3, 1);
					rangeRight.Style = headingStyleLeft;
					rangeColHeading = sheet.Cells.get_Range(6, 1, 1, 7);
					rangeColHeading.Style = headingStyle;

					
					foreach (DataRow dr in dt.Rows) 
					{
						newAgencyId = dr["AgencyId"].ToString();
						//						if(newAgencyId != oldAgencyId)
					{
						row++;
						dataRows++;
						col = 1;
						oldAgencyId = newAgencyId;
						/*
					     bFirst is useless so comment it to avoid compiling warning 
					     commented by SZheng  		
						//bFirst = true;
						*/
						/*
							if(dr["DUNSNumber"].ToString() != "")
								sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ "\n" + dr["DUNSNumber"].ToString();
							else
								sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();

							sheet.Cells[row, col+2].Value = dr["Name"].ToString() + "\n" + dr["Address1"].ToString();
							if(dr["Address2"].ToString() != "")
								sheet.Cells[row, col+2].Value	+= "\n" + dr["Address2"].ToString();
							if(dr["Address3"].ToString() != "")
								sheet.Cells[row, col+2].Value	+= "\n" + dr["Address3"].ToString();
							if(dr["Address4"].ToString() != "")
								sheet.Cells[row, col+2].Value	+= "\n" + dr["Address4"].ToString();
							sheet.Cells[row, col+2].Value	+= "\n" + dr["CityStateZip"].ToString(); 
						*/
					}
						//						else
						//							bFirst = false;
						//						if(bFirst == true)
						/*{ 
							sheet.Cells[row, col+1].Value = dr["DACode"].ToString();
							if(dr["MainProgramId"].ToString() != "NPE")
								sheet.Cells[row, col+3].Value = dr["Description"].ToString();
							else
								sheet.Cells[row, col+3].Value = "NUTRITION PGM FOR ELDERLY / NSIP";
							sheet.Cells[row, col+4].Value = dr["StartDate"].ToString();
							sheet.Cells[row, col+5].Value = dr["EndDate"].ToString();
						}*/
						//						else
						//						{
						//							sheet.Cells[row, col+1].Value +=  "\n" + dr["DACode"].ToString();
						//							if(dr["MainProgramId"].ToString() != "NPE")
						//								sheet.Cells[row, col+3].Value += "\n" + dr["Description"].ToString();
						//							else
						//								sheet.Cells[row, col+3].Value += "\n" + "NUTRITION PGM FOR ELDERLY / NSIP";
						//							sheet.Cells[row, col+4].Value +=  "\n" + dr["StartDate"].ToString();
						//							sheet.Cells[row, col+5].Value +=  "\n" + dr["EndDate"].ToString();
						//						}
						
						// CER1503 Francis splitted Agency Code and Dun Num into two columns
						// and replaced the above by the follows:
						sheet.Cells[row, col].Style.Number = 49;
						sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						
						//sheet.Cells[row, col+1].Value = dr["DUNSNumber"].ToString(); CR 2450
                        sheet.Cells[row, col + 1].Value = dr["UEI"].ToString();

                        sheet.Cells[row, col+2].Value = dr["DACode"].ToString();

						sheet.Cells[row, col+3].Value = dr["Name"].ToString() + "\n" + dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col+3].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col+3].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col+3].Value	+= "\n" + dr["Address4"].ToString();
						sheet.Cells[row, col+3].Value	+= "\n" + dr["CityStateZip"].ToString(); 


						if(dr["MainProgramId"].ToString() != "NPE")
							sheet.Cells[row, col+4].Value = dr["Description"].ToString();
						else
							sheet.Cells[row, col+4].Value = "NUTRITION PGM FOR ELDERLY / NSIP";
						sheet.Cells[row, col+5].Value = dr["StartDate"].ToString();
						sheet.Cells[row, col+6].Value = dr["EndDate"].ToString();

					
					}
					/*
					rowBase = DATA_ROW_START + 2;
					rangeData = sheet.Cells.get_Range(rowBase, 1, dataRows, 6);
					rangeData.Style = textStyle;
					rangeData.RowHeight = 80;

					rangeStateCode = sheet.Cells.get_Range(rowBase, 1, dataRows, 1);
					rangeStateCode.ColumnWidth = 26;
					rangeDA = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					rangeDA.ColumnWidth = 8;
					rangeAddress = sheet.Cells.get_Range(rowBase, 3, dataRows, 1);
					rangeAddress.ColumnWidth = 28;
					rangeProgram = sheet.Cells.get_Range(rowBase, 4, dataRows, 1);
					rangeProgram.ColumnWidth = 28;
					rangeStart = sheet.Cells.get_Range(rowBase, 5, dataRows, 1);
					rangeStart.ColumnWidth = 8;
					rangeEnd = sheet.Cells.get_Range(rowBase, 6, dataRows, 1);
					rangeEnd.ColumnWidth = 8;
					*/
					// Francis splitted Agency Code and Dun Num into two columns
					// and replaced the above by the follows:
					rowBase = DATA_ROW_START + 2;
					rangeData = sheet.Cells.get_Range(rowBase, 1, dataRows, 7);
					rangeData.Style = textStyleCenter;
					rangeData = sheet.Cells.get_Range(rowBase, 4, dataRows, 3);
					rangeData.Style = textStyle;
					rangeData = sheet.Cells.get_Range(rowBase, 6, dataRows, 2);
					rangeData.Style = textStyleCenter;
					rangeData.RowHeight = 85;

					rangeStateCode = sheet.Cells.get_Range(rowBase, 1, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeStateCode = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeDA = sheet.Cells.get_Range(rowBase, 3, dataRows, 1);
					rangeDA.ColumnWidth = 8;
					rangeAddress = sheet.Cells.get_Range(rowBase, 4, dataRows, 1);
					rangeAddress.ColumnWidth = 28;
					rangeProgram = sheet.Cells.get_Range(rowBase, 5, dataRows, 1);
					rangeProgram.ColumnWidth = 28;
					rangeStart = sheet.Cells.get_Range(rowBase, 6, dataRows, 1);
					rangeStart.ColumnWidth = 8;
					rangeEnd = sheet.Cells.get_Range(rowBase, 7, dataRows, 1);
					rangeEnd.ColumnWidth = 8;


					tabIndex++;
					if(tabIndex > dtState.Rows.Count)
						break;
				}
			}

			GetUSSummaryReport(AgencyReport.SNP, reportTypeDesc, tabIndex);

			Outputreport();
		}

		private void GetSNPByProgramReport(int type)
		{
			DataTable dtProgram = agencyReport.GetPrograms();
			string reportTypeDesc = programTypeList.SelectedItem.Text.ToString().ToUpper();
			//int stateId = stateList.SelectedItem.Value;
			//int regionId = regionList.SelectedItem.Value;

			int tabIndex = 1;
			SAWorksheet sheet;
			SARange rangeData, rangeAgencyCode, rangeDUNS, rangeAddress,  rangeStateCode, rangeRegion;
			SARange rangeLeft, rangeProgramDescriptionLeft, rangeCenter, rangeRight, rangeColHeading;
			DataSet ds;
			int row, col, dataRows, rowBase;
			string programId = "";
			DataTable dt;
			string newAgencyId = "";
			string oldAgencyId = "";

			/*
			  bFirst is useless so comment it to avoid Compiling warning 
			  commented by SZheng  		
			//bool bFirst;
			*/
			
			foreach (DataRow drProgram in dtProgram.Rows) 
			{
				programId = drProgram["ProgramId"].ToString();

				ds = agencyReport.GetAgencyByProgram(type, programId, stateId, regionId, fiscalYear);
				dt = ds.Tables[0];
				DateTime dNow = DateTimeConversion.UTCConversion.ConvertUTCToEST();

				if(dt.Rows.Count != 0)
				{
					sheet = xlw.Worksheets[tabIndex];
//					sheet.Name = (drProgram["ProgramId"].ToString()=="NSIP/NPE")? "NSIP(NPE)":drProgram["ProgramId"].ToString();
					sheet.Name = ConvertDisplay.SwitchDisplay((drProgram["ProgramId"].ToString()=="NSIP/NPE")? "NSIP(NPE)":drProgram["ProgramId"].ToString(), 0, "ProgramId");
					SetupPage(AgencyReport.SNP, sheet);
		
					row = DATA_ROW_START + 1;
					col = DATA_COL_START;
					dataRows = 0;
					/*
					 bFirst is useless so comment it to avoid compiling warning 
					 commented by SZheng  		
					//bFirst = true;
					*/
					/*
					//sheet.Cells.MergeCells(1,1,1,6);
					sheet.Cells.MergeCells(1,1,1,4);
					sheet.Cells[1,1].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells.MergeCells(2,1,1,4);
					sheet.Cells[2,1].Value = "ORGANIZATIONAL UNIT MAINTENANCE";
					sheet.Cells[2,1].Style = headingStyle; 
					
					
					sheet.Cells[3,1].Value = "Program: (Total Agencies: " + dt.Rows.Count + ")";
					sheet.Cells.MergeCells(3,2,1,2);
					if (type == AgencyReport.SNP)
					{
						sheet.Cells[3,2].Value = "AGENCY MASTER DIRECTORY";
					}
					else 
					{
						sheet.Cells[3,2].Value = "LOCAL AGENCY MASTER DIRECTORY";
					}
					sheet.Cells[3,2].Style = headingStyle;
					sheet.Cells[3,4].Value = reportDate;
					sheet.Cells[3,4].Style = headingStyle;
					
					sheet.Cells[4,1].Value = drProgram["Description"].ToString();
					sheet.Cells.MergeCells(4,2,1,2);
					sheet.Cells[4,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,4].Value = reportTime;
					sheet.Cells[4,2].Style = headingStyle;
					sheet.Cells[4,4].Style = headingStyle;
					
					sheet.Cells[6,1].Value = "AGENCY CODE/DUNS Number";
					sheet.Cells[6,2].Value = "AGENCY NAME";
					sheet.Cells[6,3].Value = "STATE";
					sheet.Cells[6,4].Value = "REGION";
					

					rangeLeft = sheet.Cells.get_Range(3, 1, 3, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft = sheet.Cells.get_Range(4, 1, 1, 1);
					rangeProgramDescriptionLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft.RowHeight = 35;
					rangeCenter = sheet.Cells.get_Range(2, 3, 3, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 5, 3, 1);
					rangeRight.Style = headingStyleLeft;
					rangeColHeading = sheet.Cells.get_Range(6, 1, 1, 6);
					rangeColHeading.Style = headingStyle;
					*/

					//CER1503 Francis added new column for DUNS Number, replacing the above code by the follows:
					sheet.Cells.MergeCells(1,1,1,5);
					sheet.Cells[1,1].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells.MergeCells(2,1,1,5);
					sheet.Cells[2,1].Value = "ORGANIZATIONAL UNIT MAINTENANCE";
					sheet.Cells[2,1].Style = headingStyle; 
					
					sheet.Cells.MergeCells(3,1,1,2);
					sheet.Cells[3,1].Value = "Program: (Total Agencies: " + dt.Rows.Count + ")";
					sheet.Cells.MergeCells(3,3,1,2);
					if (type == AgencyReport.SNP)
					{
						sheet.Cells[3,3].Value = "AGENCY MASTER DIRECTORY";
					}
					else 
					{
						sheet.Cells[3,3].Value = "LOCAL AGENCY MASTER DIRECTORY";
					}
					sheet.Cells[3,3].Style = headingStyle;

					sheet.Cells[3,5].Value = reportDate;
					sheet.Cells[3,5].Style = headingStyle;

					sheet.Cells.MergeCells(4,1,1,2);
					sheet.Cells[4,1].Value = drProgram["Description"].ToString();
					
					sheet.Cells.MergeCells(4,3,1,2);
					sheet.Cells[4,3].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,5].Value = reportTime;
					sheet.Cells[4,3].Style = headingStyle;
					sheet.Cells[4,5].Style = headingStyle;
					
					sheet.Cells[6,1].Value = "AGENCY CODE";

					//sheet.Cells[6,2].Value = "DUNS Number"; CR 2540
                    sheet.Cells[6, 2].Value = "UEI Number";
                    sheet.Cells[6,3].Value = "AGENCY NAME";
					sheet.Cells[6,4].Value = "STATE";
					sheet.Cells[6,5].Value = "REGION";
					

					rangeLeft = sheet.Cells.get_Range(3, 1, 3, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft = sheet.Cells.get_Range(4, 1, 1, 1);
					rangeProgramDescriptionLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft.RowHeight = 35;
					rangeCenter = sheet.Cells.get_Range(2, 3, 3, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 5, 3, 1);
					rangeRight.Style = headingStyleLeft;
					rangeColHeading = sheet.Cells.get_Range(6, 1, 1, 6);
					rangeColHeading.Style = headingStyle;


					foreach (DataRow dr in dt.Rows) 
					{
						newAgencyId = dr["AgencyId"].ToString();
						
						row++;
						dataRows++;
						col = 1;
						oldAgencyId = newAgencyId;
						/*
					      bFirst is useless so comment it to avoid compiling warning 
					      commented by SZheng  		
						  //bFirst = true;
						*/
						/*if(dr["DUNSNumber"].ToString() != "")
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ " / " + dr["DUNSNumber"].ToString();
						else
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						sheet.Cells[row, col+2].Value = dr["State"].ToString();
						sheet.Cells[row, col+3].Value = dr["RegionName"].ToString();
						
						sheet.Cells[row, col+1].Value = dr["Name"].ToString();
						*/
						// CER1503 Francis splitted Agency Code and Dun Num into two columns
						// and replaced the above by the follows:
						sheet.Cells[row, col].Style.Number = 49;
						sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
                        //sheet.Cells[row, col+1].Value = dr["DUNSNumber"].ToString(); CR 2540
                        sheet.Cells[row, col + 1].Value = dr["UEI"].ToString();
                        sheet.Cells[row, col+2].Value = dr["Name"].ToString();
						sheet.Cells[row, col+3].Value = dr["State"].ToString();
						sheet.Cells[row, col+4].Value = dr["RegionName"].ToString();
					}

					rowBase = DATA_ROW_START + 2;
					rangeData = sheet.Cells.get_Range(rowBase, 1, dataRows, 6);
					rangeData.Style = textStyle;
					rangeData.RowHeight = 20;
					
					rangeAgencyCode = sheet.Cells.get_Range(rowBase, 1, dataRows, 1);
					rangeAgencyCode.ColumnWidth = 13;
					rangeAgencyCode.Style = textStyleCenter;

					rangeDUNS = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					rangeDUNS.ColumnWidth = 13;
					rangeDUNS.Style = textStyleCenter;
					//rangeDA = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					//rangeDA.ColumnWidth = 40;
					rangeAddress = sheet.Cells.get_Range(rowBase, 3, dataRows, 1);
					rangeAddress.ColumnWidth = 40;
					rangeAddress.Style = textStyleCenter;
					
					rangeStateCode = sheet.Cells.get_Range(rowBase, 4, dataRows, 1);
					rangeStateCode.ColumnWidth = 5;
					rangeStateCode.Style = textStyleCenter;

					rangeRegion = sheet.Cells.get_Range(rowBase, 5, dataRows, 1);
					rangeRegion.ColumnWidth = 15;
					rangeRegion.Style = textStyleCenter;
					


					tabIndex++;
					if(tabIndex > dtProgram.Rows.Count)
						break;
				}
			}

			GetUSSummaryForSNPByProgramReport(type, reportTypeDesc, tabIndex);

			Outputreport();
		}

		private void GetFSPReport(int reportType)
		{
			DataTable dtState = agencyReport.GetStates(regionId, stateId);

			int tabIndex = 1;
			SAWorksheet sheet;
			SARange rangeData, rangeStateCode, rangeAddress, rangeStart, rangeEnd, rangeTotal;
			SARange rangeLeft, rangeCenter, rangeRight, rangeColHeading;
			DataSet ds;
			int row, col, dataRows, rowBase;
			int stateCode = 0;
			DataTable dt;
			string reportTypeDesc = reportPointList.SelectedItem.Text.ToString().ToUpper();

			foreach (DataRow drState in dtState.Rows) 
			{
				stateCode = Convert.ToInt32(drState["StateId"]);
				ds = agencyReport.GetAgency(reportType, stateCode, fiscalYear);
				dt = ds.Tables[0];
				DateTime dNow = DateTimeConversion.UTCConversion.ConvertUTCToEST();
				if(dt.Rows.Count != 0)
				{
					sheet = xlw.Worksheets[tabIndex];
					sheet.Name = drState["ShortName"].ToString();
					SetupPage(reportType, sheet);
		
					row = DATA_ROW_START + 2;
					col = DATA_COL_START;
					dataRows = 0;
					/*
					sheet.Cells.MergeCells(1,1,1,4);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells[2,2].Value =  "FOOD AND NUTRITION SERVICE";
					sheet.Cells.MergeCells(2,3,1,2);
				
					sheet.Cells[3,2].Value =  "FOOD STAMP " + reportTypeDesc;
					sheet.Cells.MergeCells(3,3,1,2);

					sheet.Cells[4,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[4,2].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,3].Value = reportDate;
					sheet.Cells.MergeCells(4,3,1,2);

					sheet.Cells[5,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[5,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,3].Value = reportTime;
					sheet.Cells.MergeCells(5,3,1,2);

					sheet.Cells[7,1].Value = "AGENCY CODE/DUNS Number";
					sheet.Cells[7,2].Value = "NAME AND ADDRESS";
					sheet.Cells[7,3].Value = "START";
					sheet.Cells[7,4].Value = "END";

					rangeLeft = sheet.Cells.get_Range(2, 1, 4, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeCenter = sheet.Cells.get_Range(2, 2, 4, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 3, 4, 1);
					rangeRight.Style = headingStyleRight;
					rangeColHeading = sheet.Cells.get_Range(7, 1, 1, 4);
					rangeColHeading.Style = headingStyleLeft;


					sheet.Cells.MergeCells(1,1,1,4);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells[2,2].Value =  "FOOD AND NUTRITION SERVICE";
					sheet.Cells.MergeCells(2,3,1,2);
				
					sheet.Cells[3,2].Value =  "FOOD STAMP " + reportTypeDesc;
					sheet.Cells.MergeCells(3,3,1,2);

					sheet.Cells[4,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[4,2].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,3].Value = reportDate;
					sheet.Cells.MergeCells(4,3,1,2);

					sheet.Cells[5,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[5,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,3].Value = reportTime;
					sheet.Cells.MergeCells(5,3,1,2);

					sheet.Cells[7,1].Value = "AGENCY CODE/DUNS Number";
					sheet.Cells[7,2].Value = "NAME AND ADDRESS";
					sheet.Cells[7,3].Value = "START";
					sheet.Cells[7,4].Value = "END";

					rangeLeft = sheet.Cells.get_Range(2, 1, 4, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeCenter = sheet.Cells.get_Range(2, 2, 4, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 3, 4, 1);
					rangeRight.Style = headingStyleRight;
					rangeColHeading = sheet.Cells.get_Range(7, 1, 1, 4);
					rangeColHeading.Style = headingStyleLeft;
					*/

					//CER1503 Francis added new column for DUNS Number, replacing the above code by the follows:
					sheet.Cells.MergeCells(1,1,1,5);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					//sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells.MergeCells(2,1,1,5);
					sheet.Cells[2,1].Value = "FOOD AND NUTRITION SERVICE";
					
					//sheet.Cells.MergeCells(2,2,1,2);
					//sheet.Cells.MergeCells(2,4,1,2);
					sheet.Cells.MergeCells(3,1,1,5);
//					sheet.Cells[3,1].Value = "FOOD STAMP " + reportTypeDesc;
					sheet.Cells[3,1].Value = "SUPPLEMENTAL NUTRITION ASSISTANCE " + reportTypeDesc;
					
					sheet.Cells[4,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[4,3].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,4].Value = reportDate;
					sheet.Cells.MergeCells(4,1,1,2);
					sheet.Cells.MergeCells(4,4,1,2);

					sheet.Cells[5,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[5,3].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,4].Value = reportTime;
					sheet.Cells.MergeCells(5,1,1,2);
					sheet.Cells.MergeCells(5,4,1,2);

					sheet.Cells[7,1].Value = "AGENCY CODE";
					//sheet.Cells[7,2].Value = "DUNS Number";CR 2540
                    sheet.Cells[7, 2].Value = "UEI Number";
                    sheet.Cells[7,3].Value = "NAME AND ADDRESS";
					sheet.Cells[7,4].Value = "START";
					sheet.Cells[7,5].Value = "END";

					rangeCenter = sheet.Cells.get_Range(1, 1, 3, 5);
					rangeCenter.Style = headingStyle;	
					
					rangeLeft = sheet.Cells.get_Range(4, 1, 2, 2);
					rangeLeft.Style = headingStyleLeft;

					rangeCenter = sheet.Cells.get_Range(4, 3, 2, 2);
					rangeCenter.Style = headingStyle;	
			
					rangeRight = sheet.Cells.get_Range(4, 4, 2, 2);
					rangeRight.Style = headingStyleRight;


					rangeColHeading = sheet.Cells.get_Range(7, 1, 1, 5);
					rangeColHeading.Style = headingStyle;
					
					foreach (DataRow dr in dt.Rows) 
					{  
						row++;
						/*if(dr["DUNSNumber"].ToString() != "")
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ "\n" + dr["DUNSNumber"].ToString();
						else
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						//sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ "\n" + dr["DUNSNumber"].ToString();;
						sheet.Cells[row, col+1].Value = dr["Name"].ToString();
						
						if(dr["Address1"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address4"].ToString();
						if((dr["CityStateZip"].ToString().StartsWith(",") != true))
							sheet.Cells[row, col+1].Value	+= "\n" + dr["CityStateZip"].ToString(); 
						
						sheet.Cells[row, col+2].Value = dr["Start"].ToString();
						sheet.Cells[row, col+3].Value = dr["Stop"].ToString();
						*/
						// CER1503 Francis splitted Agency Code and Dun Num into two columns
						// and replaced the above by the follows:
						sheet.Cells[row, col].Style.Number = 49;
						sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						//sheet.Cells[row, col+1].Value = dr["DUNSNumber"].ToString(); CR 2540
                        sheet.Cells[row, col + 1].Value = dr["UEI"].ToString();
                        sheet.Cells[row, col+2].Value = dr["Name"].ToString();
						if(dr["Address1"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address4"].ToString();
						if((dr["CityStateZip"].ToString().StartsWith(",") != true))
							sheet.Cells[row, col+2].Value	+= "\n" + dr["CityStateZip"].ToString(); 
					
						
						sheet.Cells[row, col+3].Value = dr["Start"].ToString();
						sheet.Cells[row, col+4].Value = dr["Stop"].ToString();
						///////////////////////////////////////////////////////////////////
					}
					
					dataRows = Convert.ToInt32(dt.Rows.Count);
					rowBase = DATA_ROW_START + 3;

					rangeData = sheet.Cells.get_Range(rowBase, 1, dataRows, 5);
					rangeData.Style = textStyle;
					rangeData.RowHeight = 85;

					rangeStateCode = sheet.Cells.get_Range(rowBase, 1, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeStateCode = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeAddress = sheet.Cells.get_Range(rowBase, 3, dataRows, 1);
					rangeAddress.ColumnWidth = 35;
					rangeStart = sheet.Cells.get_Range(rowBase, 4, dataRows, 1);
					rangeStart.ColumnWidth = 10;						
					rangeEnd = sheet.Cells.get_Range(rowBase, 5, dataRows, 1);
					rangeEnd.ColumnWidth = 10;
				
					// Total Line
					sheet.Cells[row+2, 1].Value = "TOTAL: ";
					sheet.Cells[row+2, 2].Value = dt.Rows.Count.ToString();
					rangeTotal = sheet.Cells.get_Range(row+2, 1, 1, 2);
					rangeTotal.Style = headingStyleLeft;
				
					tabIndex++;
					if(tabIndex > dtState.Rows.Count)
						break;
				}
			}
			
//			GetUSSummaryReport(reportType, "FOOD STAMP " + reportTypeDesc, tabIndex);
			GetUSSummaryReport(reportType, "SUPPLEMENTAL NUTRITION ASSISTANCE " + reportTypeDesc, tabIndex);

			Outputreport();
		}

		private void GetFSPByProgramReport(int type)
		{
			//DataTable dtState = agencyReport.GetStates(regionId, stateId);
			DataTable dtProgram = agencyReport.GetPrograms();
			string reportTypeDesc = reportPointList.SelectedItem.Text.ToString().ToUpper();
			
			int tabIndex = 1;
			SAWorksheet sheet;
			SARange rangeData, rangeStateCode, rangeDA, rangeAddress, rangeProgram; //rangeStart, rangeEnd;
			SARange rangeLeft, rangeProgramDescriptionLeft, rangeCenter, rangeRight, rangeColHeading;
			
			DataSet ds;
			int row, col, dataRows, rowBase;
			//int stateCode = 0;
			DataTable dt;
			string programId = "";

			foreach (DataRow drProgram in dtProgram.Rows) 
			{
				programId = drProgram["ProgramId"].ToString();

				ds = agencyReport.GetAgencyByProgram(type, programId, stateId, regionId, fiscalYear);
				
				//stateCode = Convert.ToInt32(drState["StateId"]);
				//ds = agencyReport.GetAgency(reportType, stateCode, fiscalYear);
				dt = ds.Tables[0];
				DateTime dNow = DateTimeConversion.UTCConversion.ConvertUTCToEST();
				if(dt.Rows.Count != 0)
				{
					sheet = xlw.Worksheets[tabIndex];
//					sheet.Name = (drProgram["ProgramId"].ToString()=="NSIP/NPE")? "NSIP(NPE)":drProgram["ProgramId"].ToString();
					sheet.Name = ConvertDisplay.SwitchDisplay((drProgram["ProgramId"].ToString()=="NSIP/NPE")? "NSIP(NPE)":drProgram["ProgramId"].ToString(), 0, "ProgramId");
					
					//---------------------

					if (sheet.Name.ToString().IndexOf("FSP.") == 0)
						sheet.Name = "SNAP." + sheet.Name.Substring(4);

					//---------------------

					SetupPage(AgencyReport.FSP_SA, sheet);
		
					row = DATA_ROW_START + 1;
					col = DATA_COL_START;
					dataRows = 0;
					/*
					sheet.Cells.MergeCells(1,1,1,4);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells.MergeCells(2,1,1,4);
					sheet.Cells[2,1].Value =  "FOOD AND NUTRITION SERVICE / FOOD STAMP STATE AGENCIES";
					sheet.Cells[2,1].Style = headingStyle; 
					
					sheet.Cells[3,1].Value = "Program: (Total Agencies: " + dt.Rows.Count + ")";
					sheet.Cells.MergeCells(3,2,1,2);
					sheet.Cells[3,2].Value = "AGENCY MASTER DIRECTORY";
					sheet.Cells[3,2].Style = headingStyle;
					sheet.Cells[3,4].Value = reportDate;
					sheet.Cells[3,4].Style = headingStyle;

					sheet.Cells[4,1].Value = drProgram["Description"].ToString();
					sheet.Cells.MergeCells(4,2,1,2);
					sheet.Cells[4,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,4].Value = reportTime;
					sheet.Cells[4,2].Style = headingStyle;
					sheet.Cells[4,4].Style = headingStyle;

					sheet.Cells[6,1].Value = "AGENCY CODE/DUNS Number";
					sheet.Cells[6,2].Value = "AGENCY NAME";
					sheet.Cells[6,3].Value = "STATE";
					sheet.Cells[6,4].Value = "REGION";

					rangeLeft = sheet.Cells.get_Range(3, 1, 3, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft = sheet.Cells.get_Range(4, 1, 1, 1);
					rangeProgramDescriptionLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft.RowHeight = 35;
					rangeCenter = sheet.Cells.get_Range(2, 3, 3, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 5, 3, 1);
					rangeRight.Style = headingStyleLeft;
					rangeColHeading = sheet.Cells.get_Range(6, 1, 1, 6);
					rangeColHeading.Style = headingStyle;
					*/
					// CER1503 Francis splitted Agency Code and Dun Num into two columns
					// and replaced the above by the follows:
					sheet.Cells.MergeCells(1,1,1,5);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells.MergeCells(2,1,1,5);
					sheet.Cells[2,1].Value =  "FOOD AND NUTRITION SERVICE / SUPPLEMENTAL NUTRITION ASSISTANCE STATE AGENCIES";
					sheet.Cells[2,1].Style = headingStyle; 
					
					sheet.Cells.MergeCells(3,1,1,2);
					sheet.Cells[3,1].Value = "Program: (Total Agencies: " + dt.Rows.Count + ")";
					sheet.Cells.MergeCells(3,3,1,2);
					sheet.Cells[3,3].Value = "AGENCY MASTER DIRECTORY";
					sheet.Cells[3,3].Style = headingStyle;
					sheet.Cells[3,5].Value = reportDate;
					sheet.Cells[3,5].Style = headingStyle;
					
					sheet.Cells.MergeCells(4,1,1,2);
					sheet.Cells[4,1].Value = drProgram["Description"].ToString();
					sheet.Cells.MergeCells(4,3,1,2);
					sheet.Cells[4,3].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,5].Value = reportTime;
					sheet.Cells[4,3].Style = headingStyle;
					sheet.Cells[4,5].Style = headingStyle;

					sheet.Cells[6,1].Value = "AGENCY CODE";
					//sheet.Cells[6,2].Value = "DUNS Number"; CR 2540
                    sheet.Cells[6, 2].Value = "UEI Number";
                    sheet.Cells[6,3].Value = "AGENCY NAME";
					sheet.Cells[6,4].Value = "STATE";
					sheet.Cells[6,5].Value = "REGION";

					rangeLeft = sheet.Cells.get_Range(3, 1, 2, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft = sheet.Cells.get_Range(4, 1, 1, 1);
					rangeProgramDescriptionLeft.Style = headingStyleLeft;
					rangeProgramDescriptionLeft.RowHeight = 35;
					rangeCenter = sheet.Cells.get_Range(2, 3, 3, 1);
					rangeCenter.Style = headingStyle;			
					rangeRight = sheet.Cells.get_Range(2, 5, 3, 1);
					rangeRight.Style = headingStyleLeft;
					rangeColHeading = sheet.Cells.get_Range(6, 1, 1, 6);
					rangeColHeading.Style = headingStyle;
					//////////////////////////////////////////////////////////////////////

					
					foreach (DataRow dr in dt.Rows) 
					{  
						row++;
						/*
						if(dr["DUNSNumber"].ToString() != "")
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ " / " + dr["DUNSNumber"].ToString();
						else
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						sheet.Cells[row, col+2].Value = dr["State"].ToString();
						sheet.Cells[row, col+3].Value = dr["RegionName"].ToString();
						sheet.Cells[row, col+1].Value = dr["Name"].ToString();
						*/
						// CER1503 Francis splitted Agency Code and Dun Num into two columns
						// and replaced the above by the follows:
						sheet.Cells[row, col].Style.Number = 49;
						sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						//sheet.Cells[row, col+1].Value = dr["DUNSNumber"].ToString(); CR 2540
                        sheet.Cells[row, col + 1].Value = dr["UEI"].ToString();
                        sheet.Cells[row, col+2].Value = dr["Name"].ToString();
						sheet.Cells[row, col+3].Value = dr["State"].ToString();
						sheet.Cells[row, col+4].Value = dr["RegionName"].ToString();
						
					}
					
					dataRows = Convert.ToInt32(dt.Rows.Count);
					rowBase = DATA_ROW_START + 2;

					rangeData = sheet.Cells.get_Range(rowBase, 1, dataRows, 6);
					rangeData.Style = textStyle;
					//rangeData.AutofitHeight();

					rangeStateCode = sheet.Cells.get_Range(rowBase, 1, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeStateCode = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeDA = sheet.Cells.get_Range(rowBase, 3, dataRows, 1);
					rangeDA.ColumnWidth = 40;
					rangeAddress = sheet.Cells.get_Range(rowBase, 4, dataRows, 1);
					rangeAddress.ColumnWidth = 5;
					rangeAddress.Style = textStyleCenter;
					rangeProgram = sheet.Cells.get_Range(rowBase, 5, dataRows, 1);
					rangeProgram.ColumnWidth = 15;
				
					// Total Line
					/*sheet.Cells[row+2, 1].Value = "TOTAL: ";
					sheet.Cells[row+2, 2].Value = dt.Rows.Count.ToString();
					rangeTotal = sheet.Cells.get_Range(row+2, 1, 1, 2);
					rangeTotal.Style = headingStyleLeft;
					*/
					tabIndex++;
					if(tabIndex > dtProgram.Rows.Count)
						break;
				}
			}
			
//			GetUSSummaryForSNPByProgramReport(type, "FOOD STAMP " + reportTypeDesc, tabIndex);
			GetUSSummaryForSNPByProgramReport(type, "SUPPLEMENTAL NUTRITION ASSISTANCE " + reportTypeDesc, tabIndex);

			Outputreport();
		}

		private void GetFSPInvtReport()
		{
			DataTable dtState = agencyReport.GetStates(regionId, stateId);

			int tabIndex = 1;
			SAWorksheet sheet;
			SARange rangeData, rangeStateCode, rangeAddress, rangeStart, rangeEnd, rangeType, rangeTotal;
			SARange rangeLeft, rangeCenter, rangeRight, rangeColHeading;
			DataSet ds;
			int row, col, dataRows, rowBase;
			int stateCode = 0;
			DataTable dt;
			int totalIPBNK, totalIPCC, totalIPCU, totalIPGOV, totalIPOTH, totalIPPO, totalIPSL;
			string reportTypeDesc = reportPointList.SelectedItem.Text.ToString().ToUpper();

			foreach (DataRow drState in dtState.Rows) 
			{
				stateCode = Convert.ToInt32(drState["StateId"]);
				ds = agencyReport.GetAgency(AgencyReport.FSP_INVENTORY, stateCode, fiscalYear);
				dt = ds.Tables[0];
				DateTime dNow = DateTimeConversion.UTCConversion.ConvertUTCToEST();
				if(dt.Rows.Count != 0)
				{
					sheet = xlw.Worksheets[tabIndex];
					sheet.Name = drState["ShortName"].ToString();
					SetupPage(AgencyReport.FSP_INVENTORY, sheet);

					row = DATA_ROW_START + 2;
					col = DATA_COL_START;
					dataRows = 0;
					totalIPBNK = 0;
					totalIPCC = 0;
					totalIPCU = 0;
					totalIPGOV = 0;
					totalIPOTH = 0;
					totalIPPO = 0;
					totalIPSL = 0;		
					/*
					sheet.Cells.MergeCells(1,1,1,5);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells[2,2].Value = "FOOD AND NUTRITION SERVICE";
					sheet.Cells.MergeCells(2,2,1,2);
					sheet.Cells.MergeCells(2,4,1,2);
				
					sheet.Cells[3,2].Value = "FOOD STAMP " + reportTypeDesc;
					sheet.Cells.MergeCells(3,2,1,2);
					sheet.Cells.MergeCells(3,4,1,2);

					sheet.Cells[4,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[4,2].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,4].Value = reportDate;
					sheet.Cells.MergeCells(4,2,1,2);
					sheet.Cells.MergeCells(4,4,1,2);

					sheet.Cells[5,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[5,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,4].Value = reportTime;
					sheet.Cells.MergeCells(5,2,1,2);
					sheet.Cells.MergeCells(5,4,1,2);

					sheet.Cells[7,1].Value = "AGENCY CODE/DUNS Number";
					sheet.Cells[7,2].Value = "NAME AND ADDRESS";
					sheet.Cells[7,3].Value = "TYPE";
					sheet.Cells[7,4].Value = "START";
					sheet.Cells[7,5].Value = "END";
  
					rangeLeft = sheet.Cells.get_Range(2, 1, 4, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeCenter = sheet.Cells.get_Range(2, 2, 4, 1);
					rangeCenter.Style = headingStyle;				
					rangeRight = sheet.Cells.get_Range(2, 4, 4, 1);
					rangeRight.Style = headingStyleRight;
					rangeColHeading = sheet.Cells.get_Range(7, 1, 1, 5);
					rangeColHeading.Style = headingStyleLeft;
					*/
					// CER1503 Francis splitted Agency Code and Dun Num into two columns
					// and replaced the above by the follows:
					sheet.Cells.MergeCells(1,1,1,6);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					//sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells.MergeCells(2,1,1,6);
					sheet.Cells[2,1].Value = "FOOD AND NUTRITION SERVICE";
					
					//sheet.Cells.MergeCells(2,2,1,2);
					//sheet.Cells.MergeCells(2,4,1,2);
					sheet.Cells.MergeCells(3,1,1,6);
//					sheet.Cells[3,1].Value = "FOOD STAMP " + reportTypeDesc;
					sheet.Cells[3,1].Value = "SUPPLEMENTAL NUTRITION ASSISTANCE " + reportTypeDesc;
					//sheet.Cells.MergeCells(3,2,1,2);
					//sheet.Cells.MergeCells(3,4,1,2);

					sheet.Cells[4,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[4,3].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,5].Value = reportDate;
					sheet.Cells.MergeCells(4,1,1,2);
					sheet.Cells.MergeCells(4,5,1,2);

					sheet.Cells[5,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[5,3].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,5].Value = reportTime;
					sheet.Cells.MergeCells(5,1,1,2);
					sheet.Cells.MergeCells(5,5,1,2);

					sheet.Cells[7,1].Value = "AGENCY CODE";
					//sheet.Cells[7,2].Value = "DUNS Number";CR 2540
                    sheet.Cells[7, 2].Value = "UEI Number";
                    sheet.Cells[7,3].Value = "NAME AND ADDRESS";
					sheet.Cells[7,4].Value = "TYPE";
					sheet.Cells[7,5].Value = "START";
					sheet.Cells[7,6].Value = "END";
					
					rangeCenter = sheet.Cells.get_Range(1, 1, 3, 6);
					rangeCenter.Style = headingStyle;	
					
					rangeLeft = sheet.Cells.get_Range(4, 1, 2, 2);
					rangeLeft.Style = headingStyleLeft;

					rangeCenter = sheet.Cells.get_Range(4, 3, 2, 2);
					rangeCenter.Style = headingStyle;	
			
					rangeRight = sheet.Cells.get_Range(4, 5, 2, 2);
					rangeRight.Style = headingStyleRight;


					rangeColHeading = sheet.Cells.get_Range(7, 1, 1, 6);
					rangeColHeading.Style = headingStyle;




					dt = ds.Tables[0];
					foreach (DataRow dr in dt.Rows) 
					{
						row++;
						//sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ "\n" + dr["DUNSNumber"].ToString();
						/*
						if(dr["DUNSNumber"].ToString() != "")
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ "\n" + dr["DUNSNumber"].ToString();
						else
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						sheet.Cells[row, col+1].Value = dr["Name"].ToString();
						if(dr["Address1"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address4"].ToString();
						if((dr["CityStateZip"].ToString().StartsWith(",") != true))
							sheet.Cells[row, col+1].Value	+= "\n" + dr["CityStateZip"].ToString(); 
					
						sheet.Cells[row, col+2].Value = dr["InventoryTypeId"].ToString();
						sheet.Cells[row, col+3].Value = dr["Start"].ToString();
						sheet.Cells[row, col+4].Value = dr["Stop"].ToString();
						*/
						// CER1503 Francis splitted Agency Code and Dun Num into two columns
						// and replaced the above by the follows:
						sheet.Cells[row, col].Style.Number = 49;
						sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						//sheet.Cells[row, col+1].Value = dr["DUNSNumber"].ToString(); CR 2450
                        sheet.Cells[row, col + 1].Value = dr["UEI"].ToString();
                        sheet.Cells[row, col+2].Value = dr["Name"].ToString();
						if(dr["Address1"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address4"].ToString();
						if((dr["CityStateZip"].ToString().StartsWith(",") != true))
							sheet.Cells[row, col+2].Value	+= "\n" + dr["CityStateZip"].ToString(); 
					
						sheet.Cells[row, col+3].Value = dr["InventoryTypeId"].ToString();
						sheet.Cells[row, col+4].Value = dr["Start"].ToString();
						sheet.Cells[row, col+5].Value = dr["Stop"].ToString();



						switch(dr["InventoryTypeId"].ToString())
						{
							case "IPBNK":
								totalIPBNK++;
								break;
							case "IPCC":
								totalIPCC++;
								break;
							case "IPCU":
								totalIPCU++;
								break;
							case "IPGOV":
								totalIPGOV++;
								break;
							case "IPOTH":
								totalIPOTH++;
								break;
							case "IPPO":
								totalIPPO++;
								break;
							case "IPSL":
								totalIPSL++;
								break;
						}
					}

					dataRows = Convert.ToInt32(dt.Rows.Count);
					rowBase = DATA_ROW_START + 3;

					rangeData = sheet.Cells.get_Range(rowBase, 1, dataRows, 6);
					rangeData.Style = textStyle;
					rangeData.RowHeight = 85;

					rangeStateCode = sheet.Cells.get_Range(rowBase, 1, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeStateCode = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeAddress = sheet.Cells.get_Range(rowBase, 3, dataRows, 1);
					rangeAddress.ColumnWidth = 35;
					rangeType = sheet.Cells.get_Range(rowBase, 4, dataRows, 1);
					rangeType.ColumnWidth = 8;						
					rangeStart = sheet.Cells.get_Range(rowBase, 5, dataRows, 1);
					rangeStart.ColumnWidth = 10;						
					rangeEnd = sheet.Cells.get_Range(rowBase, 6, dataRows, 1);
					rangeEnd.ColumnWidth = 10;

					// Total Lines
					DataTable dtInvn = lookup.GetInventoryType();
					int totalBase = row+2;
					for(int i = 0; i < dtInvn.Rows.Count; i++)
					{
						/*
						sheet.Cells[totalBase+i, 1].Value = dtInvn.Rows[i]["Descrpt"].ToString();
						switch(dtInvn.Rows[i]["InventoryTypeId"].ToString())
						{
							case "IPBNK":
								sheet.Cells[totalBase+i, 2].Value = totalIPBNK.ToString();
								break;
							case "IPCC":
								sheet.Cells[totalBase+i, 2].Value = totalIPCC.ToString();
								break;
							case "IPCU":
								sheet.Cells[totalBase+i, 2].Value = totalIPCU.ToString();
								break;
							case "IPGOV":
								sheet.Cells[totalBase+i, 2].Value = totalIPGOV.ToString();
								break;
							case "IPOTH":
								sheet.Cells[totalBase+i, 2].Value = totalIPOTH.ToString();
								break;
							case "IPPO":
								sheet.Cells[totalBase+i, 2].Value = totalIPPO.ToString();
								break;
							case "IPSL":
								sheet.Cells[totalBase+i, 2].Value = totalIPSL.ToString();
								break;
						}
						*/
						// CER1503 Francis splitted Agency Code and Dun Num into two columns
						// and replaced the above by the follows:

						sheet.Cells.MergeCells(totalBase+i,1,1,2);
						sheet.Cells[totalBase+i, 1].Value = dtInvn.Rows[i]["Descrpt"].ToString();
						switch(dtInvn.Rows[i]["InventoryTypeId"].ToString())
						{
							case "IPBNK":
								sheet.Cells[totalBase+i, 3].Value = totalIPBNK.ToString();
								break;
							case "IPCC":
								sheet.Cells[totalBase+i, 3].Value = totalIPCC.ToString();
								break;
							case "IPCU":
								sheet.Cells[totalBase+i, 3].Value = totalIPCU.ToString();
								break;
							case "IPGOV":
								sheet.Cells[totalBase+i, 3].Value = totalIPGOV.ToString();
								break;
							case "IPOTH":
								sheet.Cells[totalBase+i, 3].Value = totalIPOTH.ToString();
								break;
							case "IPPO":
								sheet.Cells[totalBase+i, 3].Value = totalIPPO.ToString();
								break;
							case "IPSL":
								sheet.Cells[totalBase+i, 3].Value = totalIPSL.ToString();
								break;
						}
					}			

					rangeTotal = sheet.Cells.get_Range(totalBase, 1, 7, 3);
					rangeTotal.Style = headingStyleLeft;

					tabIndex++;
					if(tabIndex > dtState.Rows.Count)
						break;
				}
			}

//			GetUSSummaryReport(AgencyReport.FSP_INVENTORY, "FOOD STAMP " + reportTypeDesc, tabIndex);
			GetUSSummaryReport(AgencyReport.FSP_INVENTORY, "SUPPLEMENTAL NUTRITION ASSISTANCE " + reportTypeDesc, tabIndex);

			Outputreport();
		}


		private void GetFSPImplAgency()
		{
			DataTable dtState = agencyReport.GetStates(regionId, stateId);

			int tabIndex = 1;
			SAWorksheet sheet;
			SARange rangeData, rangeStateCode, rangeAddress, rangeStart, rangeEnd, rangeType;
			SARange rangeLeft, rangeCenter, rangeRight, rangeColHeading;
			DataSet ds;
			int row, col, dataRows, rowBase;
			int stateCode = 0;
			DataTable dt;
			
			string reportTypeDesc = reportPointList.SelectedItem.Text.ToString().ToUpper();

			foreach (DataRow drState in dtState.Rows) 
			{
				stateCode = Convert.ToInt32(drState["StateId"]);
				ds = agencyReport.GetAgency(AgencyReport.FSP_IMPLAGENCY, stateCode, fiscalYear);
				dt = ds.Tables[0];
				DateTime dNow = DateTimeConversion.UTCConversion.ConvertUTCToEST();
				if(dt.Rows.Count != 0)
				{
					sheet = xlw.Worksheets[tabIndex];
					sheet.Name = drState["ShortName"].ToString();
					SetupPage(AgencyReport.FSP_IMPLAGENCY, sheet);

					row = DATA_ROW_START + 2;
					col = DATA_COL_START;
					dataRows = 0;
	
					/*
					sheet.Cells.MergeCells(1,1,1,5);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells[2,2].Value = "FOOD AND NUTRITION SERVICE";
					sheet.Cells.MergeCells(2,2,1,2);
					sheet.Cells.MergeCells(2,4,1,2);
				
					sheet.Cells[3,2].Value = "FOOD STAMP " + reportTypeDesc;
					sheet.Cells.MergeCells(3,2,1,2);
					sheet.Cells.MergeCells(3,4,1,2);

					sheet.Cells[4,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[4,2].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,4].Value = reportDate;
					sheet.Cells.MergeCells(4,2,1,2);
					sheet.Cells.MergeCells(4,4,1,2);

					sheet.Cells[5,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[5,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,4].Value = reportTime;
					sheet.Cells.MergeCells(5,2,1,2);
					sheet.Cells.MergeCells(5,4,1,2);

					sheet.Cells[7,1].Value = "AGENCY CODE/DUNS Number";
					sheet.Cells[7,2].Value = "NAME AND ADDRESS";
					sheet.Cells[7,3].Value = "TYPE";
					sheet.Cells[7,4].Value = "START";
					sheet.Cells[7,5].Value = "END";
  
					rangeLeft = sheet.Cells.get_Range(2, 1, 4, 1);
					rangeLeft.Style = headingStyleLeft;
					rangeCenter = sheet.Cells.get_Range(2, 2, 4, 1);
					rangeCenter.Style = headingStyle;				
					rangeRight = sheet.Cells.get_Range(2, 4, 4, 1);
					rangeRight.Style = headingStyleRight;
					rangeColHeading = sheet.Cells.get_Range(7, 1, 1, 5);
					rangeColHeading.Style = headingStyleLeft;
					*/
					// CER1503 Francis splitted Agency Code and Dun Num into two columns
					// and replaced the above by the follows:
					sheet.Cells.MergeCells(1,1,1,6);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					//sheet.Cells[1,1].Style = headingStyle;
					
					sheet.Cells.MergeCells(2,1,1,6);
					sheet.Cells[2,1].Value = "FOOD AND NUTRITION SERVICE";
					
					//sheet.Cells.MergeCells(2,2,1,2);
					//sheet.Cells.MergeCells(2,4,1,2);
					sheet.Cells.MergeCells(3,1,1,6);
					//					sheet.Cells[3,1].Value = "FOOD STAMP " + reportTypeDesc;
					sheet.Cells[3,1].Value = "SUPPLEMENTAL NUTRITION ASSISTANCE " + reportTypeDesc;
					//sheet.Cells.MergeCells(3,2,1,2);
					//sheet.Cells.MergeCells(3,4,1,2);

					sheet.Cells[4,1].Value = "REGION: " + drState["RegionName"].ToString();
					sheet.Cells[4,3].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,5].Value = reportDate;
					sheet.Cells.MergeCells(4,1,1,2);
					sheet.Cells.MergeCells(4,5,1,2);

					sheet.Cells[5,1].Value = "STATE: " + drState["StateName"].ToString();
					sheet.Cells[5,3].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,5].Value = reportTime;
					sheet.Cells.MergeCells(5,1,1,2);
					sheet.Cells.MergeCells(5,5,1,2);

					sheet.Cells[7,1].Value = "AGENCY CODE";
					//sheet.Cells[7,2].Value = "DUNS Number"; CR 2540
                    sheet.Cells[7, 2].Value = "UEI Number";
                    sheet.Cells[7,3].Value = "NAME AND ADDRESS";
					//sheet.Cells[7,4].Value = "TYPE";
					sheet.Cells[7,4].Value = "START";
					sheet.Cells[7,5].Value = "END";
					
					rangeCenter = sheet.Cells.get_Range(1, 1, 3, 6);
					rangeCenter.Style = headingStyle;	
					
					rangeLeft = sheet.Cells.get_Range(4, 1, 2, 2);
					rangeLeft.Style = headingStyleLeft;

					rangeCenter = sheet.Cells.get_Range(4, 3, 2, 2);
					rangeCenter.Style = headingStyle;	
			
					rangeRight = sheet.Cells.get_Range(4, 5, 2, 2);
					rangeRight.Style = headingStyleRight;


					rangeColHeading = sheet.Cells.get_Range(7, 1, 1, 6);
					rangeColHeading.Style = headingStyle;




					dt = ds.Tables[0];
					foreach (DataRow dr in dt.Rows) 
					{
						row++;
						//sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ "\n" + dr["DUNSNumber"].ToString();
						/*
						if(dr["DUNSNumber"].ToString() != "")
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString()+ "\n" + dr["DUNSNumber"].ToString();
						else
							sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						sheet.Cells[row, col+1].Value = dr["Name"].ToString();
						if(dr["Address1"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col+1].Value	+= "\n" + dr["Address4"].ToString();
						if((dr["CityStateZip"].ToString().StartsWith(",") != true))
							sheet.Cells[row, col+1].Value	+= "\n" + dr["CityStateZip"].ToString(); 
					
						sheet.Cells[row, col+2].Value = dr["InventoryTypeId"].ToString();
						sheet.Cells[row, col+3].Value = dr["Start"].ToString();
						sheet.Cells[row, col+4].Value = dr["Stop"].ToString();
						*/
						// CER1503 Francis splitted Agency Code and Dun Num into two columns
						// and replaced the above by the follows:
						
						sheet.Cells[row, col].Style.Number = 49;
						sheet.Cells[row, col].Value = dr["AgencyCode"].ToString();
						//sheet.Cells[row, col+1].Value = dr["DUNSNumber"].ToString(); CR 2540
                        sheet.Cells[row, col + 1].Value = dr["UEI"].ToString();
                        sheet.Cells[row, col+2].Value = dr["Name"].ToString();
						if(dr["Address1"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address1"].ToString();
						if(dr["Address2"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address2"].ToString();
						if(dr["Address3"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address3"].ToString();
						if(dr["Address4"].ToString() != "")
							sheet.Cells[row, col+2].Value	+= "\n" + dr["Address4"].ToString();
						if((dr["CityStateZip"].ToString().StartsWith(",") != true))
							sheet.Cells[row, col+2].Value	+= "\n" + dr["CityStateZip"].ToString(); 
					
						
						sheet.Cells[row, col+3].Value = dr["Start"].ToString();
						sheet.Cells[row, col+4].Value = dr["Stop"].ToString();



//						switch(dr["InventoryTypeId"].ToString())
//						{
//							case "IPBNK":
//								totalIPBNK++;
//								break;
//							case "IPCC":
//								totalIPCC++;
//								break;
//							case "IPCU":
//								totalIPCU++;
//								break;
//							case "IPGOV":
//								totalIPGOV++;
//								break;
//							case "IPOTH":
//								totalIPOTH++;
//								break;
//							case "IPPO":
//								totalIPPO++;
//								break;
//							case "IPSL":
//								totalIPSL++;
//								break;
//						}
					}

					dataRows = Convert.ToInt32(dt.Rows.Count);
					rowBase = DATA_ROW_START + 3;

					rangeData = sheet.Cells.get_Range(rowBase, 1, dataRows, 6);
					rangeData.Style = textStyle;
					rangeData.RowHeight = 85;

					rangeStateCode = sheet.Cells.get_Range(rowBase, 1, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeStateCode = sheet.Cells.get_Range(rowBase, 2, dataRows, 1);
					rangeStateCode.ColumnWidth = 13;
					rangeAddress = sheet.Cells.get_Range(rowBase, 3, dataRows, 1);
					rangeAddress.ColumnWidth = 35;
					rangeType = sheet.Cells.get_Range(rowBase, 4, dataRows, 1);
					rangeType.ColumnWidth = 8;						
					rangeStart = sheet.Cells.get_Range(rowBase, 5, dataRows, 1);
					rangeStart.ColumnWidth = 10;						
					rangeEnd = sheet.Cells.get_Range(rowBase, 6, dataRows, 1);
					rangeEnd.ColumnWidth = 10;

//					// Total Lines
//					DataTable dtInvn = lookup.GetInventoryType();
//					int totalBase = row+2;
//					for(int i = 0; i < dtInvn.Rows.Count; i++)
//					{
//						/*
//						sheet.Cells[totalBase+i, 1].Value = dtInvn.Rows[i]["Descrpt"].ToString();
//						switch(dtInvn.Rows[i]["InventoryTypeId"].ToString())
//						{
//							case "IPBNK":
//								sheet.Cells[totalBase+i, 2].Value = totalIPBNK.ToString();
//								break;
//							case "IPCC":
//								sheet.Cells[totalBase+i, 2].Value = totalIPCC.ToString();
//								break;
//							case "IPCU":
//								sheet.Cells[totalBase+i, 2].Value = totalIPCU.ToString();
//								break;
//							case "IPGOV":
//								sheet.Cells[totalBase+i, 2].Value = totalIPGOV.ToString();
//								break;
//							case "IPOTH":
//								sheet.Cells[totalBase+i, 2].Value = totalIPOTH.ToString();
//								break;
//							case "IPPO":
//								sheet.Cells[totalBase+i, 2].Value = totalIPPO.ToString();
//								break;
//							case "IPSL":
//								sheet.Cells[totalBase+i, 2].Value = totalIPSL.ToString();
//								break;
//						}
//						*/
//						// CER1503 Francis splitted Agency Code and Dun Num into two columns
//						// and replaced the above by the follows:
//
//						sheet.Cells.MergeCells(totalBase+i,1,1,2);
//						sheet.Cells[totalBase+i, 1].Value = dtInvn.Rows[i]["Descrpt"].ToString();
//						switch(dtInvn.Rows[i]["InventoryTypeId"].ToString())
//						{
//							case "IPBNK":
//								sheet.Cells[totalBase+i, 3].Value = totalIPBNK.ToString();
//								break;
//							case "IPCC":
//								sheet.Cells[totalBase+i, 3].Value = totalIPCC.ToString();
//								break;
//							case "IPCU":
//								sheet.Cells[totalBase+i, 3].Value = totalIPCU.ToString();
//								break;
//							case "IPGOV":
//								sheet.Cells[totalBase+i, 3].Value = totalIPGOV.ToString();
//								break;
//							case "IPOTH":
//								sheet.Cells[totalBase+i, 3].Value = totalIPOTH.ToString();
//								break;
//							case "IPPO":
//								sheet.Cells[totalBase+i, 3].Value = totalIPPO.ToString();
//								break;
//							case "IPSL":
//								sheet.Cells[totalBase+i, 3].Value = totalIPSL.ToString();
//								break;
//						}
//					}			
//
//					rangeTotal = sheet.Cells.get_Range(totalBase, 1, 7, 3);
//					rangeTotal.Style = headingStyleLeft;
//
					tabIndex++;
					if(tabIndex > dtState.Rows.Count)
						break;
				}
			}

			//			GetUSSummaryReport(AgencyReport.FSP_INVENTORY, "FOOD STAMP " + reportTypeDesc, tabIndex);
			GetUSSummaryReport(AgencyReport.FSP_IMPLAGENCY, "SUPPLEMENTAL NUTRITION ASSISTANCE " + reportTypeDesc, tabIndex);

			Outputreport();
		}


		private void GetUSSummaryReport(int reportType, string reportTypeDesc, int tabIndex)
		{
			int firstDataRow = 0;

			SAWorksheet sheet = xlw.Worksheets[tabIndex];
			sheet.Name = "U.S.";
			SetupPage(reportType, sheet);
		
			switch (reportType)
			{
				case AgencyReport.FSP_INVENTORY:
				case AgencyReport.FSP_MAIL:
				case AgencyReport.FSP_PROJ:
				case AgencyReport.FSP_RECON:
				case AgencyReport.FSP_SA:
				case AgencyReport.FSP_IMPLAGENCY:
					sheet.Cells.MergeCells(1,1,1,5);
					sheet.Cells[1,1].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(2,1,1,5);
					sheet.Cells[2,1].Value =  "FOOD AND NUTRITION SERVICE";
					sheet.Cells[2,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(3,1,1,5);	
					sheet.Cells[3,1].Value = reportTypeDesc;
					sheet.Cells[3,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(4,2,1,2);
					sheet.Cells[4,2].Value = "MASTER DIRECTORY REPORT";
					sheet.Cells[4,2].Style = headingStyle;
					sheet.Cells.MergeCells(4,4,1,2);
					sheet.Cells[4,4].Value = reportDate;
					sheet.Cells[4,4].Style = headingStyleRight;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(5,2,1,2);
					sheet.Cells[5,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[5,2].Style = headingStyle;
					sheet.Cells.MergeCells(5,4,1,2);
					sheet.Cells[5,4].Value = reportTime;
					sheet.Cells[5,4].Style = headingStyleRight;
					//----------------------------------------------------------------
					sheet.Cells[7,1].Value = "REGION";
					sheet.Cells[7,1].Style = headingStyleLeft;
					sheet.Cells[7,2].Value = "STATE";
					sheet.Cells[7,2].Style = headingStyleLeft;
					sheet.Cells[7,3].Value = "COUNT";
					sheet.Cells[7,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(7, 1, 1, 2).Style = headingStyleLeft;
					sheet.Cells.get_Range(7, 3, 1, 1).Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(1, 1, 1, 1).ColumnWidth = 20;
					sheet.Cells.get_Range(1, 2, 1, 1).ColumnWidth = 20;
					sheet.Cells.get_Range(1, 3, 1, 1).ColumnWidth = 20;
					sheet.Cells.get_Range(1, 4, 1, 1).ColumnWidth = 10;
					sheet.Cells.get_Range(1, 5, 1, 1).ColumnWidth = 10;
					//----------------------------------------------------------------
					firstDataRow = 8;
					break;
				case AgencyReport.SNP:
					sheet.Cells.MergeCells(1, 2, 1, 2);
					sheet.Cells[1,2].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,2].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(2, 2, 1, 2);
					sheet.Cells[2,2].Value =  "ORGANIZATIONAL UNIT MAINTENANCE";
					sheet.Cells[2,2].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(3, 2, 1, 2);	
					sheet.Cells[3,2].Value = "AGENCY MASTER DIRECTORY";
					sheet.Cells[3,2].Style = headingStyle;
					sheet.Cells[3,4].Value = reportDate;
					sheet.Cells[3,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(4, 2, 1, 2);
					sheet.Cells[4,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,2].Style = headingStyle;
					sheet.Cells[4,4].Value = reportTime;
					sheet.Cells[4,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells[6,1].Value = "REGION";
					sheet.Cells[6,1].Style = headingStyleLeft;
					sheet.Cells[6,2].Value = "STATE";
					sheet.Cells[6,2].Style = headingStyleLeft;
					sheet.Cells[6,3].Value = "COUNT";
					sheet.Cells[6,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(6, 1, 1, 1).Style = headingStyleLeft;
					sheet.Cells.get_Range(6, 2, 1, 2).Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(1, 1, 1, 1).ColumnWidth = 20;
					sheet.Cells.get_Range(1, 2, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 3, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 4, 1, 1).ColumnWidth = 16;
					//----------------------------------------------------------------
					firstDataRow = 7;
					break;
				case AgencyReport.CSFP:
					sheet.Cells.MergeCells(1, 1, 1, 3);
					sheet.Cells[1,1].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells[2,2].Value =  "CSFP LOCAL AGENCY DIRECTORY";
					sheet.Cells[2,2].Style = headingStyle;
					sheet.Cells[2,3].Value = reportDate;
					sheet.Cells[2,3].Style = headingStyleRight;
					//----------------------------------------------------------------
					sheet.Cells[3,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[3,2].Style = headingStyle;
					sheet.Cells[3,3].Value = reportTime;
					sheet.Cells[3,3].Style = headingStyleRight;
					//----------------------------------------------------------------
					sheet.Cells[5,1].Value = "REGION";
					sheet.Cells[5,1].Style = headingStyleLeft;
					sheet.Cells[5,2].Value = "STATE";
					sheet.Cells[5,2].Style = headingStyleLeft;
					sheet.Cells[5,3].Value = "COUNT";
					sheet.Cells[5,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(5, 1, 1, 1).Style = headingStyleLeft;
					sheet.Cells.get_Range(5, 2, 1, 2).Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(1, 1, 1, 1).ColumnWidth = 30;
					sheet.Cells.get_Range(1, 2, 1, 1).ColumnWidth = 30;
					sheet.Cells.get_Range(1, 3, 1, 1).ColumnWidth = 30;
					//----------------------------------------------------------------
					firstDataRow = 6;
					break;
			}



			DataSet dsTotal = agencyReport.GetAgencyCount(reportType, fiscalYear);
			DataTable dtTotal = dsTotal.Tables[0];
			SARange rangeData;
			int totalRegion = 0, totalUS = 0;
			int row = firstDataRow;
			for (int i=0; i<dtTotal.Rows.Count; i++)
			{
				rangeData = sheet.Cells.get_Range(row, 1, 1, 3);
				rangeData.Style = textStyle;
				rangeData.RowHeight = 10.8;
				sheet.Cells[row,1].Value = dtTotal.Rows[i][1].ToString();
				sheet.Cells[row,2].Value = dtTotal.Rows[i][4].ToString();
				sheet.Cells[row,3].Value = dtTotal.Rows[i][5].ToString();
				sheet.Cells[row,3].Format.Number = "#,##0";
				sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				totalRegion += Convert.ToInt32(dtTotal.Rows[i][5]);
				totalUS += Convert.ToInt32(dtTotal.Rows[i][5]);
				row++;
				if (i < dtTotal.Rows.Count-1)
				{
					/*
					 * If next record starts a new region, insert regional total
					 */
					if (dtTotal.Rows[i][0].ToString() != dtTotal.Rows[i+1][0].ToString())
					{
						rangeData = sheet.Cells.get_Range(row, 1, 1, 3);
						rangeData.Style = textStyle;
						rangeData.RowHeight = 15;
						sheet.Cells[row,1].Value = dtTotal.Rows[i][1].ToString();
						sheet.Cells[row,2].Value = dtTotal.Rows[i][2].ToString() + " Total:";
						sheet.Cells[row,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						sheet.Cells[row,2].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
						sheet.Cells[row,2].Format.Font.Bold = 1;
						sheet.Cells[row,3].Value = totalRegion;
						sheet.Cells[row,3].Format.Number = "#,##0";
						sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
						sheet.Cells[row,3].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
						sheet.Cells[row,3].Format.Font.Bold = 1;
						row++;
						totalRegion = 0;
					}
				}
				else
				{
					/*
					 * Insert regional total after the last record
					 */
					rangeData = sheet.Cells.get_Range(row, 1, 1, 3);
					rangeData.Style = textStyle;
					rangeData.RowHeight = 15;
					sheet.Cells[row,1].Value = dtTotal.Rows[i][1].ToString();
					sheet.Cells[row,2].Value = dtTotal.Rows[i][2].ToString() + " Total:";
					sheet.Cells[row,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
					sheet.Cells[row,2].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
					sheet.Cells[row,2].Format.Font.Bold = 1;
					sheet.Cells[row,3].Value = totalRegion;
					sheet.Cells[row,3].Format.Number = "#,##0";
					sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheet.Cells[row,3].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
					sheet.Cells[row,3].Format.Font.Bold = 1;
					row++;
				}
			}

			/*
			 * Loop thru first column (REGION) to eliminate duplicate region names
			 */
			for (int i=row-1; firstDataRow+1<=i; i--)
			{
				if (sheet.Cells[i,1].Value.ToString() == sheet.Cells[i-1,1].Value.ToString())
					sheet.Cells[i,1].Value = "";
			}

			/*
			 * Insert U.S. total
			 */
			row++;
			rangeData = sheet.Cells.get_Range(row, 2, 1, 2);
			rangeData.Style = textStyle;
			sheet.Cells[row, 2].Value = "U.S. Total:";
			sheet.Cells[row,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			sheet.Cells[row,2].Format.Font.Bold = 1;
			sheet.Cells[row,3].Value = totalUS.ToString();
			sheet.Cells[row,3].Format.Number = "#,##0";
			sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[row,3].Format.Font.Bold = 1;

			sheet.PageSetup.SetPrintTitleRows(1, firstDataRow-1);
			sheet.PageSetup.SetPrintTitleColumns(1, 3);
			sheet.PageSetup.FitToPagesTall = 1;
			sheet.PageSetup.FitToPagesWide = 0;		
		}


		private void GetUSSummaryForSNPByProgramReport(int reportType, string reportTypeDesc, int tabIndex)
		{
			int firstDataRow = 0;

			SAWorksheet sheet = xlw.Worksheets[tabIndex];
			sheet.Name = "U.S.";
			SetupPage(reportType, sheet);
		
			switch (reportType)
			{
				case AgencyReport.FSP_SA:
					sheet.Cells.MergeCells(1,2,1,2);
					sheet.Cells[1,2].Value = "U. S. DEPARTMENT OF AGRICULTURE"; 
					sheet.Cells[1,2].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(2,1,1,2);
					sheet.Cells[2,2].Value =  "FOOD AND NUTRITION SERVICE / " + reportTypeDesc;
					sheet.Cells[2,2].Style = headingStyle;
					//----------------------------------------------------------------
					//sheet.Cells.MergeCells(3,1,1,5);	
					//sheet.Cells[3,1].Value = reportTypeDesc;
					//sheet.Cells[3,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(3, 2, 1, 2);
					sheet.Cells[3,2].Value = "AGENCY MASTER DIRECTORY";
					sheet.Cells[3,2].Style = headingStyle;
					//sheet.Cells.MergeCells(4,4,1,2);
					sheet.Cells[3,4].Value = reportDate;
					sheet.Cells[3,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(4,2,1,2);
					sheet.Cells[4,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,2].Style = headingStyle;
					//sheet.Cells.MergeCells(5,4,1,2);
					sheet.Cells[4,4].Value = reportTime;
					sheet.Cells[4,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells[6,1].Value = "PROGRAM";
					sheet.Cells[6,1].Style = headingStyleLeft;
					sheet.Cells[6,2].Value = "STATE";
					sheet.Cells[6,2].Style = headingStyleLeft;
					sheet.Cells[6,3].Value = "COUNT";
					sheet.Cells[6,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(6, 1, 1, 1).Style = headingStyleLeft;
					sheet.Cells.get_Range(6, 2, 1, 2).Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(1, 1, 1, 1).ColumnWidth = 20;
					sheet.Cells.get_Range(1, 2, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 3, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 4, 1, 1).ColumnWidth = 16;
					//----------------------------------------------------------------
					firstDataRow = 7;
					break;
				case AgencyReport.SNP:
					#region Sheet Style
					sheet.Cells.MergeCells(1, 2, 1, 2);
					sheet.Cells[1,2].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,2].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(2, 2, 1, 2);
					sheet.Cells[2,2].Value =  "ORGANIZATIONAL UNIT MAINTENANCE";
					sheet.Cells[2,2].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(3, 2, 1, 2);	
					sheet.Cells[3,2].Value = "AGENCY MASTER DIRECTORY";
					sheet.Cells[3,2].Style = headingStyle;
					sheet.Cells[3,4].Value = reportDate;
					sheet.Cells[3,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(4, 2, 1, 2);
					sheet.Cells[4,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,2].Style = headingStyle;
					sheet.Cells[4,4].Value = reportTime;
					sheet.Cells[4,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells[6,1].Value = "PROGRAM";
					sheet.Cells[6,1].Style = headingStyleLeft;
					sheet.Cells[6,2].Value = "STATE";
					sheet.Cells[6,2].Style = headingStyleLeft;
					sheet.Cells[6,3].Value = "COUNT";
					sheet.Cells[6,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(6, 1, 1, 1).Style = headingStyleLeft;
					sheet.Cells.get_Range(6, 2, 1, 2).Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(1, 1, 1, 1).ColumnWidth = 20;
					sheet.Cells.get_Range(1, 2, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 3, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 4, 1, 1).ColumnWidth = 16;
					//----------------------------------------------------------------
					#endregion
					firstDataRow = 7;
					break;
				case AgencyReport.CSFP:

					#region Sheet Style
					sheet.Cells.MergeCells(1, 2, 1, 2);
					sheet.Cells[1,2].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,2].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(2, 2, 1, 2);
					sheet.Cells[2,2].Value =  "ORGANIZATIONAL UNIT MAINTENANCE";
					sheet.Cells[2,2].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(3, 2, 1, 2);	
					sheet.Cells[3,2].Value = "LOCAL AGENCY MASTER DIRECTORY";
					sheet.Cells[3,2].Style = headingStyle;
					sheet.Cells[3,4].Value = reportDate;
					sheet.Cells[3,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells.MergeCells(4, 2, 1, 2);
					sheet.Cells[4,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[4,2].Style = headingStyle;
					sheet.Cells[4,4].Value = reportTime;
					sheet.Cells[4,4].Style = headingStyleLeft;
					//----------------------------------------------------------------
					sheet.Cells[6,1].Value = "PROGRAM";
					sheet.Cells[6,1].Style = headingStyleLeft;
					sheet.Cells[6,2].Value = "STATE";
					sheet.Cells[6,2].Style = headingStyleLeft;
					sheet.Cells[6,3].Value = "COUNT";
					sheet.Cells[6,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(6, 1, 1, 1).Style = headingStyleLeft;
					sheet.Cells.get_Range(6, 2, 1, 2).Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(1, 1, 1, 1).ColumnWidth = 20;
					sheet.Cells.get_Range(1, 2, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 3, 1, 1).ColumnWidth = 28;
					sheet.Cells.get_Range(1, 4, 1, 1).ColumnWidth = 16;
					//----------------------------------------------------------------
					#endregion
					firstDataRow = 7;
					break;
					/*
					#region
					sheet.Cells.MergeCells(1, 1, 1, 3);
					sheet.Cells[1,1].Value = "NATIONAL DATA BANK VERSION 8.2 - SPECIAL NUTRITION PROGRAMS"; 
					sheet.Cells[1,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells[2,2].Value =  "CSFP LOCAL AGENCY DIRECTORY";
					sheet.Cells[2,2].Style = headingStyle;
					sheet.Cells[2,3].Value = reportDate;
					sheet.Cells[2,3].Style = headingStyleRight;
					//----------------------------------------------------------------
					sheet.Cells[3,2].Value = "FISCAL YEAR " + fiscalYear.ToString();
					sheet.Cells[3,2].Style = headingStyle;
					sheet.Cells[3,3].Value = reportTime;
					sheet.Cells[3,3].Style = headingStyleRight;
					//----------------------------------------------------------------
					sheet.Cells[5,1].Value = "REGION";
					sheet.Cells[5,1].Style = headingStyleLeft;
					sheet.Cells[5,2].Value = "STATE";
					sheet.Cells[5,2].Style = headingStyleLeft;
					sheet.Cells[5,3].Value = "COUNT";
					sheet.Cells[5,1].Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(5, 1, 1, 1).Style = headingStyleLeft;
					sheet.Cells.get_Range(5, 2, 1, 2).Style = headingStyle;
					//----------------------------------------------------------------
					sheet.Cells.get_Range(1, 1, 1, 1).ColumnWidth = 30;
					sheet.Cells.get_Range(1, 2, 1, 1).ColumnWidth = 30;
					sheet.Cells.get_Range(1, 3, 1, 1).ColumnWidth = 30;
					//----------------------------------------------------------------
					#endregion
					firstDataRow = 7;
					break;*/
			}



			DataSet dsTotal = agencyReport.GetProgramCount(reportType, fiscalYear);
			DataTable dtTotal = dsTotal.Tables[0];
			SARange rangeData;
			int totalRegion = 0, totalUS = 0;
			int row = firstDataRow;
			for (int i=0; i<dtTotal.Rows.Count; i++)
			{
				rangeData = sheet.Cells.get_Range(row, 1, 1, 3);
				rangeData.Style = textStyle;
				rangeData.RowHeight = 10.8;
//				sheet.Cells[row,1].Value = dtTotal.Rows[i][0].ToString();
				sheet.Cells[row,1].Value = ConvertDisplay.SwitchDisplay(dtTotal.Rows[i][0].ToString(), 0, "ProgramId");

				sheet.Cells[row,2].Value = dtTotal.Rows[i][1].ToString();
				sheet.Cells[row,3].Value = dtTotal.Rows[i][2].ToString();
				sheet.Cells[row,3].Format.Number = "#,##0";
				sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				totalRegion += Convert.ToInt32(dtTotal.Rows[i][2]);
				totalUS += Convert.ToInt32(dtTotal.Rows[i][2]);
				row++;
				if (i < dtTotal.Rows.Count-1)
				{
					/*
					 * If next record starts a new region, insert regional total
					 */
					if (dtTotal.Rows[i][0].ToString().Trim() != dtTotal.Rows[i+1][0].ToString().Trim())
					{
						rangeData = sheet.Cells.get_Range(row, 1, 1, 3);
						rangeData.Style = textStyle;
						rangeData.RowHeight = 15;
//						sheet.Cells[row,1].Value = dtTotal.Rows[i][0].ToString();
//						sheet.Cells[row,2].Value = dtTotal.Rows[i][0].ToString() + " Total:";
						sheet.Cells[row,1].Value = ConvertDisplay.SwitchDisplay(dtTotal.Rows[i][0].ToString(), 0, "ProgramId");
						sheet.Cells[row,2].Value = ConvertDisplay.SwitchDisplay(dtTotal.Rows[i][0].ToString(), 0, "ProgramId") + " Total:";
						sheet.Cells[row,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						sheet.Cells[row,2].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
						sheet.Cells[row,2].Format.Font.Bold = 1;
						sheet.Cells[row,3].Value = totalRegion;
						sheet.Cells[row,3].Format.Number = "#,##0";
						sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
						sheet.Cells[row,3].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
						sheet.Cells[row,3].Format.Font.Bold = 1;
						row++;
						totalRegion = 0;
					}
				}
				else
				{
					/*
					 * Insert regional total after the last record
					 */
					rangeData = sheet.Cells.get_Range(row, 1, 1, 3);
					rangeData.Style = textStyle;
					rangeData.RowHeight = 15;
//					sheet.Cells[row,1].Value = dtTotal.Rows[i][0].ToString();
//					sheet.Cells[row,2].Value = dtTotal.Rows[i][0].ToString() + " Total:";
					sheet.Cells[row,1].Value = ConvertDisplay.SwitchDisplay(dtTotal.Rows[i][0].ToString(), 0, "ProgramId");
					sheet.Cells[row,2].Value = ConvertDisplay.SwitchDisplay(dtTotal.Rows[i][0].ToString(), 0, "ProgramId") + " Total:";

					sheet.Cells[row,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
					sheet.Cells[row,2].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
					sheet.Cells[row,2].Format.Font.Bold = 1;
					sheet.Cells[row,3].Value = totalRegion;
					sheet.Cells[row,3].Format.Number = "#,##0";
					sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheet.Cells[row,3].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;
					sheet.Cells[row,3].Format.Font.Bold = 1;
					row++;
				}
			}

			/*
			 * Loop thru first column (REGION) to eliminate duplicate region names
			 */
			for (int i=row-1; firstDataRow+1<=i; i--)
			{
				if (sheet.Cells[i,1].Value.ToString().Trim() == sheet.Cells[i-1,1].Value.ToString().Trim())
					sheet.Cells[i,1].Value = "";
			}

			/*
			 * Insert U.S. total
			 */
			row++;
			rangeData = sheet.Cells.get_Range(row, 2, 1, 2);
			rangeData.Style = textStyle;
			sheet.Cells[row, 2].Value = "U.S. Total:";
			sheet.Cells[row,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			sheet.Cells[row,2].Format.Font.Bold = 1;
			sheet.Cells[row,3].Value = totalUS.ToString();
			sheet.Cells[row,3].Format.Number = "#,##0";
			sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[row,3].Format.Font.Bold = 1;

			sheet.PageSetup.SetPrintTitleRows(1, firstDataRow-1);
			sheet.PageSetup.SetPrintTitleColumns(1, 3);
			sheet.PageSetup.FitToPagesTall = 1;
			sheet.PageSetup.FitToPagesWide = 0;		
		}

        
		public void ButtonReport_Click(object sender, System.EventArgs e)
		{
			xlw = new SAExcelApplicationClass();
			InitStyle();

			regionId	= Convert.ToInt32(regionList.SelectedItem.Value);
			stateId		= Convert.ToInt32(stateList.SelectedItem.Value);
			fiscalYear = fiscalYearList.SelectedItem.Value.ToString();
			DateTime dtReport = DateTimeConversion.UTCConversion.ConvertUTCToEST();
			reportDate = "DATE: " + dtReport.ToString("MM/dd/yyyy");
			reportTime = "TIME: " + dtReport.ToLongTimeString();
			
			if(RadioSNP.Checked)
			{
				
				switch(programTypeList.SelectedItem.Value.ToString())
				{
					case "State Agency":
						//if (tabName == "SNPMDBYPROGRAM")
						if (ListType.SelectedValue == "ByProgram")
						{
							GetSNPByProgramReport(AgencyReport.SNP);
						}
						else 
						{
							GetSNPReport();
						}
						break;
					case "Local Agency":
						//if (tabName == "SNPMDBYPROGRAM")
						if (ListType.SelectedValue == "ByProgram")
						{
							GetSNPByProgramReport(AgencyReport.CSFP);
						}
						else 
						{
							GetCSFPReport();
						}
						
						break;
				}
			}
			else if (RadioFSP.Checked)
			{
				switch(reportPointList.SelectedItem.Value.ToString())
				{
					
					case "IMPA":
						GetFSPImplAgency();
						break;
					case "INVPT":
						GetFSPInvtReport();
						break;
					case "PROJ":
						GetFSPReport(AgencyReport.FSP_PROJ);
						break;
					case "MAIL":
						GetFSPReport(AgencyReport.FSP_MAIL);
						break;
					case "RECON":
						GetFSPReport(AgencyReport.FSP_RECON);
						break;
					case "SA":
						//if (tabName == "SNPMDBYPROGRAM")
						if (ListType.SelectedValue == "ByProgram")
						{
							GetFSPByProgramReport(AgencyReport.FSP_SA);
						}
						else 
						{
							GetFSPReport(AgencyReport.FSP_SA);
						}
						
						break;
				}
			}
		}

		private void SetupPage(int reportType, SAWorksheet sheet)
		{
			int numCol = DATA_ROW_START;
			switch(reportType)
			{
				case AgencyReport.CSFP: 
					numCol--;
					break;
				default:
					numCol = numCol + 1;
					
					break;
			}
			if (ListType.SelectedValue == "ByProgram")
			{
				sheet.PageSetup.Orientation = SAXlPageOrientation.saxlPortrait;
			}
			else 
			{
				sheet.PageSetup.Orientation = SAXlPageOrientation.saxlLandscape;
			}
			sheet.PageSetup.RightMargin = RIGHT_MARGIN;
			sheet.PageSetup.BottomMargin = BOTTOM_MARGIN;
			sheet.PageSetup.SetPrintTitleColumns(1, HEADING_COLS); 
			sheet.PageSetup.SetPrintTitleRows(1, numCol);
			//sheet.PageSetup.CenterFooter = FOOTER_PAGE;
			sheet.PageSetup.FooterMargin = FOOTER_MARGIN;
		}

		private void SetupPageByProgram(int reportType, SAWorksheet sheet)
		{
			int numCol = DATA_ROW_START_BY_PROGRAM;
			switch(reportType)
			{
				case AgencyReport.CSFP: 
					numCol--;
					break;
				default:
					numCol = numCol + 2;
					break;
			}
			sheet.PageSetup.RightMargin = RIGHT_MARGIN;
			sheet.PageSetup.BottomMargin = BOTTOM_MARGIN;
			sheet.PageSetup.SetPrintTitleColumns(1, HEADING_COLS); 
			sheet.PageSetup.SetPrintTitleRows(1, numCol);
			//sheet.PageSetup.CenterFooter = FOOTER_PAGE;
			sheet.PageSetup.FooterMargin = FOOTER_MARGIN;
		}

		private void InitStyle()
		{
			// set general styles
			myFont =  xlw.CreateFont();
			myFont.Name = "Arial";
			myFont.Size = 8;

			textStyle = xlw.CreateStyle();
			textStyle.Font = myFont;
			textStyle.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			textStyle.VerticalAlignment = SACellVerticalAlignment.savaTop;
			textStyle.WrapText = 1;

			textStyleCenter = xlw.CreateStyle();
			textStyleCenter.Font = myFont;
			textStyleCenter.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			textStyleCenter.VerticalAlignment = SACellVerticalAlignment.savaTop;
			textStyleCenter.WrapText = 1;
						
			headingStyle = xlw.CreateStyle();
			headingStyle.Font = myFont;
			headingStyle.Font.Size = 8;
			headingStyle.Font.Bold = 1;
			headingStyle.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;	
			headingStyleLeft = xlw.CreateStyle();
			headingStyleLeft.Font = myFont;
			headingStyleLeft.Font.Size = 8;
			headingStyleLeft.Font.Bold = 1;
			headingStyleLeft.WrapText = 1;
			headingStyleLeft.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;	
			headingStyleRight = xlw.CreateStyle();
			headingStyleRight.Font = myFont;
			headingStyleRight.Font.Size = 8;
			headingStyleRight.Font.Bold = 1;
			headingStyleRight.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
		}

		private void Outputreport()
		{
			if (Ndb8.Common.NdbConfiguration.DisplayFormFormat.ToUpper() == "EXCEL") 
			{
				Response.ContentType = "application/vnd.ms-excel";
			} 
			else
			{
				Response.ContentType = "text/html";
			}

			try
			{
                
                xlw.Save(@"workbook.xls", Page.Response, SASaveMethod.saOpenInExcel, SAFileFormat.saFileFormatExcel2000);
				//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
			}
			catch(Exception ex)
			{
				Page.Response.Write(ex.ToString());
			}
		}

		private void buttonReport_Click(object sender, System.EventArgs e)
		{
		
		}

		protected void ListType_SelectedIndexChanged(object sender, System.EventArgs e)
		{
			UpdateReportPointList();
		}

		protected void reportPointList_SelectedIndexChanged(object sender, System.EventArgs e) 
		{
			if (!reportPointList.SelectedItem.Value.ToString().Equals("IMPA"))
			{
				if (fiscalYearList.Items[0].ToString().Equals("All"))
					fiscalYearList.Items.Remove("All");
			}
			else
			{
				if (!fiscalYearList.Items[0].ToString().Equals("All"))
				{
					fiscalYearList.Items.Insert(0,"All");
					fiscalYearList.SelectedIndex = 0;
				}
			}


		}	

		
	}
}
