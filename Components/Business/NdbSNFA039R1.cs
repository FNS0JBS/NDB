using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSNFA039R1 : NdbReport {
		protected string[] timeArray;
		string CYMonthStart, CYMonthEnd, FYHeader, quarter;
		string reportDate, reportTime;
		//FDPIR-CE and FDPIR-NET is yearly report
		//When Q1 or Q2 or Q3 is chosen, showFDPIR_CE_NET will be set false;
		//therefore, the default value of showFDPIR_CE_NET will be set false
		bool showFDPIR_CE_NET = false; 
		protected int is269=0;
		ArrayList SAArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();
		protected int yearStart=2010; // use to dertemine when we will use form 269s/425

		// the flag for Individual State
		const int SQL_INDV_SA = 0;
		// the flag for Region/Nation Total
		const int SQL_TOTAL = 1;

		public NdbSNFA039R1() 
		{
			this.ReportName = "SNFA039R1";
		}

		public override SAExcelApplication GenerateWorkBook() {
			DataSet dsState, dsFDPIR;
			DataView dvFDPIR, dvFDPIR_CE, dvFDPIR_NET;
			string sql, regionId, regionName, regionShortName, regionLabel, stateName, worksheetName = "";
			string emptyRegion = "", emptyState = "";
			int timeStrYear;

			//get a dataset including RegionID, Name and shortName 
			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);		
			DataTable dtRegion = dsRegion.Tables[0];

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			//set Start forCYMonth and End forCYMonth
            CYMonthStart = (timeStrYear-1) + "10";

			quarter = timeStr.Substring(5,1);
				switch (quarter)
				{
					case "1":	CYMonthEnd = (timeStrYear-1) + "12"; 
								break;
					case "2":	CYMonthEnd = timeStrYear + "03";	
								break;
					case "3":	CYMonthEnd = timeStrYear + "06";	
								break;
					//FDPIR-CE and FDPIR-NET is yearly report
					//When Q4 or QF is chosen, showFDPIR_CE_NET will be set true;
					case "4":	
					case "F":	CYMonthEnd = timeStrYear + "09"; 						        
								showFDPIR_CE_NET = true;
								break;
				}

			FYHeader = "FISCAL YEAR " + timeStrYear + "   Quarter " + quarter;

			xlApp = new SAExcelApplication();

            //Open the excel template for 269S or 425
			if (Convert.ToInt32(timeStrYear)>=yearStart)
			{
              xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA039R1425.xlsx", false);
				is269=0;
			}
			else 
			{
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA039R1.xlsx", false);
				is269=1;
			}

			//Set the report date and time 
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss") + "   ";

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];

			//Location Tree chooses "ALL"
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				emptyRegion = "Location:  ALL";
				emptyState = "";

                //Get FDPIR data for Individual State 
				dsFDPIR = GetFDPIRData("ALL", SQL_INDV_SA,is269);

				//Get Region data for Region/Nationa Totals
				DataSet dsRegionTotal = GetFDPIRData("0", SQL_TOTAL,is269);
				//
				// Loop through each region and individual states within region
				//
				for (int regionIndex = -8; regionIndex <= -2; regionIndex++)
				{
					regionId = regionIndex.ToString();
					sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;					
					dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					//set RegionName
					regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
					regionLabel = "Region:  " + regionName;
					regionShortName = dsState.Tables[0].Rows[0][2].ToString();
                     
					//filter the dataset based on AgencyID
					dsFDPIR.Tables[0].DefaultView.RowFilter = "RegionId = " + regionIndex.ToString();
					dvFDPIR = dsFDPIR.Tables[0].DefaultView;
					CategorizeAgencyId(dvFDPIR);
					for (int i = 0; i < SAArray.Count; i++)
					{
						string stateAbbr = SAArray[i].ToString().Substring(2);
						worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2)) +
							            " (" + SAArray[i].ToString() + ")";
						dsFDPIR.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dvFDPIR = dsFDPIR.Tables[0].DefaultView;
						//if show FDPIR-CE or FDPIR-NET, we will get FDPIR-CE or FDPIR-NET dataset and bind FDPIR dataset with 
						//FDPIR-NET or FDPIR-CE dataset 
						//else, we only Bind FDPIR dataset  
						if (showFDPIR_CE_NET)
						{
							if (is269==1)
							{
								dvFDPIR_CE = new DataView(dsFDPIR.Tables[1]);
								dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);
								//filter FDPIR_CE and FDPIR_NET dataset based on AgencyID
								dvFDPIR_CE.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId = 'FDPIR-CE'";
								dvFDPIR_NET.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId = 'FDPIR-NET'";
								if ((dsFDPIR.Tables[0].DefaultView.Count > 0) || 
									(dvFDPIR_CE.Count > 0) || (dvFDPIR_NET.Count > 0))
									BindData(stateAbbr, worksheetName, reportDate, reportTime, dvFDPIR, dvFDPIR_CE, dvFDPIR_NET, SQL_INDV_SA,is269);
							}
							else 
							{								
								dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);
								//filter FDPIR_NET dataset based on AgencyID							
								dvFDPIR_NET.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId in ('FDPIR-NET', 'FDPIR-NT-2YR')";
								if ((dsFDPIR.Tables[0].DefaultView.Count > 0) || (dvFDPIR_NET.Count > 0))
									BindData(stateAbbr, worksheetName, reportDate, reportTime, dvFDPIR, null, dvFDPIR_NET, SQL_INDV_SA,is269);

							}
						}
						else
						{
							if (dsFDPIR.Tables[0].DefaultView.Count > 0) 
								BindData(stateAbbr, worksheetName, reportDate, reportTime, dvFDPIR, null, null, SQL_INDV_SA,is269);
						}
					}
                    //Get Region Total Data for this Region
					GenerateRegionTotals(dsRegionTotal, regionId, regionName, regionShortName, reportDate, reportTime,is269);
				}

				//Get US Total Data
				GenerateUSTotals(reportDate, reportTime,is269);
			}
		   // location tree chose 'US'
			else if (locationStr == "0")
			{
				/**********
				 * US
				 *********/
				emptyRegion = "National Totals";
				//get US total Data
				GenerateUSTotals(reportDate, reportTime,is269);
			}
			//Location tree chose 'Region'
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				/**********
				 * Region
				 *********/
				regionId = locationStr;
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
				dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				regionLabel = "Region:  " + regionName;
				emptyRegion = regionLabel;
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();
				//Get FDPIR Data
				dsFDPIR = GetFDPIRData(locationStr, SQL_INDV_SA,is269);
				CategorizeAgencyId(dsFDPIR.Tables[0].DefaultView);
				for (int i = 0; i < SAArray.Count; i++)
				{
					string stateAbbr = SAArray[i].ToString().Substring(2);
					worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2)) + 
                                    " (" + SAArray[i].ToString() + ")";
					dsFDPIR.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvFDPIR = dsFDPIR.Tables[0].DefaultView;
					//if show FDPIR-CE or FDPIR-NET, we will get FDPIR-CE or FDPIR-NET dataset and bind FDPIR dataset with 
					//FDPIR-NET or FDPIR-CE dataset 
					//else, we only Bind FDPIR dataset 
					if (showFDPIR_CE_NET)
					{
						if (is269==1)
						{
							dvFDPIR_CE = new DataView(dsFDPIR.Tables[1]);
							dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);
							dvFDPIR_CE.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId = 'FDPIR-CE'";
							dvFDPIR_NET.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId = 'FDPIR-NET'";
							if ((dsFDPIR.Tables[0].DefaultView.Count > 0) || 
								(dvFDPIR_CE.Count > 0) || (dvFDPIR_NET.Count > 0))
								BindData(stateAbbr, worksheetName, reportDate, reportTime, dvFDPIR, dvFDPIR_CE, dvFDPIR_NET, SQL_INDV_SA,is269);
						}
						else
						{							
							dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);						
							dvFDPIR_NET.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId in ('FDPIR-NET', 'FDPIR-NT-2YR')";
							if ((dsFDPIR.Tables[0].DefaultView.Count > 0) || (dvFDPIR_NET.Count > 0))
								BindData(stateAbbr, worksheetName, reportDate, reportTime, dvFDPIR, null, dvFDPIR_NET, SQL_INDV_SA,is269);

						}
					}
					else
					{
						if (dsFDPIR.Tables[0].DefaultView.Count > 0) 
							BindData(stateAbbr, worksheetName, reportDate, reportTime, dvFDPIR, null, null, SQL_INDV_SA,is269);
					}
				}

				//Get Region Data 
				dsFDPIR = GetFDPIRData(regionId, SQL_TOTAL,is269);
				//put the Region Total into the excel file
				GenerateRegionTotals(dsFDPIR, regionId, regionName, regionShortName, reportDate, reportTime,is269);
                //put the US Total into the excel file
				GenerateUSTotals(reportDate, reportTime,is269);
			}
			//location tree chose 'State'
			else if (Convert.ToInt32(locationStr) > 0) 
			{
				/**********
				 * State
				 *********/
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				regionId = dsState.Tables[0].Rows[0][0].ToString();
				regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				regionLabel = "Region:  " + regionName;
				emptyRegion = regionLabel;
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();
				stateName = dsState.Tables[0].Rows[0][3].ToString();
				emptyState = "State:  " + stateName;
                //Get FDPIR Data
				dsFDPIR = GetFDPIRData(locationStr, SQL_INDV_SA,is269);
				CategorizeAgencyId(dsFDPIR.Tables[0].DefaultView);
				for (int i = 0; i < SAArray.Count; i++)
				{
					worksheetName = dsState.Tables[0].Rows[0][4].ToString() + " (" + SAArray[i].ToString() + ")";
					dsFDPIR.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvFDPIR = dsFDPIR.Tables[0].DefaultView;
					//if show FDPIR-CE or FDPIR-NET, we will get FDPIR-CE or FDPIR-NET dataset and bind FDPIR dataset with 
					//FDPIR-NET or FDPIR-CE dataset 
					//else, we only Bind FDPIR dataset 
					if (showFDPIR_CE_NET)
					{

						if (is269==1)
						{
							dvFDPIR_CE = new DataView(dsFDPIR.Tables[1]);
							dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);
							dvFDPIR_CE.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId = 'FDPIR-CE'";
							dvFDPIR_NET.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId = 'FDPIR-NET'";
							if ((dsFDPIR.Tables[0].DefaultView.Count > 0) || 
								(dvFDPIR_CE.Count > 0) || (dvFDPIR_NET.Count > 0))
								BindData(regionLabel, worksheetName, reportDate, reportTime, dvFDPIR, dvFDPIR_CE, dvFDPIR_NET, SQL_INDV_SA,is269);
						}
						else
						{							
							dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);							
							dvFDPIR_NET.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND ProgramId in ('FDPIR-NET', 'FDPIR-NT-2YR')";
							if ((dsFDPIR.Tables[0].DefaultView.Count > 0) || (dvFDPIR_NET.Count > 0))
								BindData(regionLabel, worksheetName, reportDate, reportTime, dvFDPIR, null, dvFDPIR_NET, SQL_INDV_SA,is269);
						}
					}
					else
					{
						if (dsFDPIR.Tables[0].DefaultView.Count > 0)
							BindData(locationStr, worksheetName, reportDate, reportTime, dvFDPIR, null, null, SQL_INDV_SA,is269);
					}
				}

				//Get Region Data 
				dsFDPIR = GetFDPIRData(regionId, SQL_TOTAL,is269);
				//put the Region Total into the excel file
				GenerateRegionTotals(dsFDPIR, regionId, regionName, regionShortName, reportDate, reportTime,is269);
                //put the US Total into the excel file
				GenerateUSTotals(reportDate, reportTime,is269);
			}


			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			int index = 0;
			for (int i = 0; i < worksheetNameArray.Count-1; i++)
			{
				if (worksheetNameArray[i].ToString() == worksheetNameArray[i+1].ToString())
				{
					index++;
					worksheetNameArray[i] += " (" + index.ToString() + ")";
					if ((i+1) == (worksheetNameArray.Count-1))
					{
						index++;
						worksheetNameArray[i+1] += " (" + index.ToString() + ")";
					}
				}
				else
				{
					if ((i > 0) && (worksheetNameArray[i-1].ToString().IndexOf(worksheetNameArray[i].ToString()) >= 0))
					{
						index++;
						worksheetNameArray[i] += " (" + index.ToString() + ")";
					}
					index = 0;
				}
			}

		    //if there is no data 
			if (worksheetNameArray.Count == 0)
			{
				SAWorksheet sheet = xlApp.Worksheets[1];

				sheet.Cells[2,1].Value = emptyRegion;
				sheet.Cells[3,1].Value = emptyState;
				sheet.Cells[4,1].Value = "";
				sheet.Cells[5,1].Value = "";
				sheet.Cells[6,1].Value = "";
				sheet.Cells[3,2].Value = FYHeader;
				sheet.Cells[1,6].Value = reportDate;
				sheet.Cells[2,6].Value = reportTime;
				//clear all the content in the excel file
				if(is269==1)
				{
					for (int row=12; row<=25; row++)
						for (int col=3; col<=4; col++)
						{
							sheet.Cells[row, col].ClearContents();
						}
                    for (int row = 12; row <= 24; row++)
                        sheet.Cells[row, 2].ClearContents();
                       
				}
				else
				{

					for (int row=12; row<=18; row++)
						for (int col=2; col<=3; col++)
						{
							sheet.Cells[row, col].ClearContents();
						}
				}
			   //Merge cell in the row 13 and merge the column 3 and 4 
				sheet.Cells.MergeCells(13,3,1,2);
				sheet.Cells[13,3].Value = "No data found for the selected criteria";
				sheet.Cells[13,3].Format.Font.Bold = 1;
				sheet.Cells[13,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				sheet.Cells[13,3].Format.VerticalAlignment = SACellVerticalAlignment.savaCenter;
				
				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
				sheet.PageSetup.LeftFooter = FOOTER_LEFT;
				sheet.PageSetup.CenterFooter = FOOTER_CENTER;				
			}
			//Set up every worksheet's format
			else
			{
				for (int i = 0; i < worksheetNameArray.Count; i++)
				{
					SAWorksheet sheet = xlApp.Worksheets[i+1];
					sheet.Name = worksheetNameArray[i].ToString();
					sheet.PageSetup.HeaderMargin = 0.25;
                    sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
                    sheet.PageSetup.LeftFooter = FOOTER_LEFT;
                    sheet.PageSetup.CenterFooter = FOOTER_CENTER;					
				}
			}

			return xlApp;
		}

		/// <summary>
		/// Get FDPIR Data 
		/// </summary>
		/// <param name="location">string</param>
		/// <param name="sqlType">int</param>
		/// <param name="is269Form">int</param>
		/// <returns>DataSet</returns>
		private DataSet GetFDPIRData(string location, int sqlType,int is269Form)
		{
			DataSet ds = null;
			//if location is 'ALL'
			if (location == "ALL")
			{
				switch (sqlType)
				{
						//If sqlType is Individual State 
					case SQL_INDV_SA:	
						if(is269Form==1)
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1", 0, CYMonthStart, CYMonthEnd, 0);
						}
						else
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1for425", 0, CYMonthStart, CYMonthEnd, 0);
						}
						break;
						//if sqlType is National Total 
					case SQL_TOTAL:	
						if(is269Form==1)
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1", 0, CYMonthStart, CYMonthEnd, 2);
						}
						else
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1for425", 0, CYMonthStart, CYMonthEnd, 2);
						}
						break;
				}
			}
			//if Location is 'Region' or 'US'		    
			else if ((Convert.ToInt32(location) < 0) ||		// get regional totals for a single region
				(Convert.ToInt32(location) == 0))		// get regional totals for all regions
			{
				switch (sqlType)
				{
					//If sqlType is Individual State 
					case SQL_INDV_SA:
						if(is269Form==1)
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1", location, CYMonthStart, CYMonthEnd, 0);
						}
						else
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1for425", location, CYMonthStart, CYMonthEnd, 0);
						}
						break;
					//if sqlType is Region total
					case SQL_TOTAL:	
						if(is269Form==1)
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1", location, CYMonthStart, CYMonthEnd, 1);
						}
						else
						{
							ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1for425", location, CYMonthStart, CYMonthEnd, 1);
						}
						break;
				}
			}
			//If location is 'State'
			else //State
			{
				if(is269Form==1)
				{
					ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1", location, CYMonthStart, CYMonthEnd, 0);
				}
				else
				{
                    ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, "POutputReportSNFA039R1for425", location, CYMonthStart, CYMonthEnd, 0);
				}
			}
			return ds;
		}                 

       /// <summary>
       /// put the agencyid from Dv to an array SAArray
       /// </summary>
       /// <param name="dv">DataView</param>
		private void CategorizeAgencyId (DataView dv)
		{
			string agencyId;

			SAArray.Clear();

			foreach (DataRowView row in dv)
			{
				agencyId = row[5].ToString().Trim();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}
		}

/// <summary>
/// put the data from the Dataset to Excel file
/// </summary>
/// <param name="location">string</param>
/// <param name="worksheetName">string</param>
/// <param name="reportDate">string</param>
/// <param name="reportTime">string</param>
/// <param name="dvFDPIR">DataView</param>
/// <param name="dvFDPIR_CE">DataView</param>
/// <param name="dvFDPIR_NET">DataView</param>
/// <param name="sqlType">int</param>
/// <param name="is269Form">int</param>
/// <returns></returns>
		private bool BindData(string location, string worksheetName,
							  string reportDate, string reportTime,
							  DataView dvFDPIR, DataView dvFDPIR_CE, DataView dvFDPIR_NET, 
			                  int sqlType,int is269Form)
		{
			SAWorksheet sheet;

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();

			// Report Header,Data and Time 
			sheet.Cells[3,2].Value = FYHeader;
			sheet.Cells[1,6].Value = reportDate;
			sheet.Cells[2,6].Value = reportTime;

			int colFDPIRFormCellId = 0, colFDPIRCellValue = 0;
			int colFDPIR_CE_NET_FormCellId = 0, colFDPIR_CE_NET_CellValue = 0;

			//Individual State Calculation 
			if (sqlType == SQL_INDV_SA)
			{
				/*
				 * Prepare worksheet for individual SA
				 */
				foreach (DataRowView row in dvFDPIR)
				{
					sheet.Cells[2,1].Value = "Region:  " + row[1].ToString();
					sheet.Cells[3,1].Value = "State:  " + row[3].ToString();	
					sheet.Cells[4,1].Value = "DA Number:  " + row[4].ToString();	
					sheet.Cells[5,1].Value = "Agency Number:  " + row[5].ToString();	
					break;
				}

               
				//If show FDPIR in the Region totals condition in the stored procedure
				//FDPIR FormcellID is in the eighth column and FDPIR CellValue is in the ninth column 
				colFDPIRFormCellId = 7;
				colFDPIRCellValue = 8;

				//If show FDPIR-NET or FDPIR-CE in the Individual state condition in the stored procedure
				//FormcellID is in the third column and CellValue is in the fourth column 
				if (showFDPIR_CE_NET)
				{
					colFDPIR_CE_NET_FormCellId = 2;
					colFDPIR_CE_NET_CellValue = 3;
				}
			}

			//Region or Nation Total Calculation 
			else  // (sqlType == SQL_TOTAL)
			{
				//Region total Calcuation
				if (location != "ALL")
				{ 
					
					 // Prepare worksheet for regional totals					 
					foreach (DataRowView row in dvFDPIR)
					{
						sheet.Cells[2,1].Value = row[1].ToString() + " Region Totals";
						break;
					}

					//If show FDPIR in the Region totals condition in the stored procedure
					//FDPIR FormcellID is in the third column and FDPIR CellValue is in the fourth column 
					colFDPIRFormCellId = 2;
					colFDPIRCellValue = 3;

					//If show FDPIR-NET or FDPIR-CE in the Region totals condition in the stored procedure
					// FDPIR-NET/FDPIR-CE FormcellID is in the third column and FDPIR-NET/FDPIR-CE CellValue is in the fourth column 
					if (showFDPIR_CE_NET)
					{
						colFDPIR_CE_NET_FormCellId = 2;
						colFDPIR_CE_NET_CellValue = 3;
					}
				}
				//Nation total Calculation 
				else
				{
					
					 //Prepare worksheet for national totals					 
					sheet.Cells[2,1].Value = "National Totals";

					//If show FDPIR in the Region totals condition in the stored procedure
					//FDPIR FormcellID is in the first column and FDPIR CellValue is in the second column 
					colFDPIRFormCellId = 0;
					colFDPIRCellValue = 1;
					//If show FDPIR-NET or FDPIR-CE in the national totals condition in the stored procedure
					//FormcellID is in the second column and CellValue is in the third column 
					if (showFDPIR_CE_NET)
					{
						colFDPIR_CE_NET_FormCellId = 1;
						colFDPIR_CE_NET_CellValue = 2;
					}
				}

				//Hide the State, ITO, DA Number, and Agency Number fields for Regional or National Total worksheet
				sheet.Cells[3,1].Value = "";
				sheet.Cells[4,1].Value = "";
				sheet.Cells[5,1].Value = "";
			}


			double[] cumulativeTotal = new double[9];
			//Mapping the cellvalue to the excel template
			foreach (DataRowView row in dvFDPIR)
			{
				// Here is 269S mapping for Program FDPIR				
				if(is269Form==1)
				{				
					switch(row[colFDPIRFormCellId].ToString().Substring(12).ToUpper())
					{
						case "10O.3":	sheet.Cells[12,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10A.3":	sheet.Cells[13,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10B.3":	sheet.Cells[14,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10C.3":	sheet.Cells[15,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10D.3":	sheet.Cells[16,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10E.3":	sheet.Cells[17,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10H.3":	sheet.Cells[18,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10I.3":	sheet.Cells[19,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10J.3":	sheet.Cells[20,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10L.3":	sheet.Cells[21,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10M.3":	sheet.Cells[22,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10N.3":	sheet.Cells[23,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
						case "10P.3":	sheet.Cells[24,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
							break;
					}
				}

				// Here is 425 mapping for Program FDPIR	
				else
				{
                  switch(row[colFDPIRFormCellId].ToString().Substring(11).ToUpper())
				  {
					  case "10D.1":	sheet.Cells[12,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
						  break;
					  case "10M.1":	sheet.Cells[13,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
						  break;
					  case "10J.1":	sheet.Cells[14,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
						  break;
					  case "10E.1":	sheet.Cells[15,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
						  break;
					  case "10F.1":	sheet.Cells[16,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
						  break;
					  case "10G.1":	sheet.Cells[17,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
						  break;
					  case "10H.1":	sheet.Cells[18,2].Value = Convert.ToInt64(row[colFDPIRCellValue]);
						  break;					  
				  }

				}
				
			}

			//We will show FDPIR-CE and FDPIR-NET
			if (showFDPIR_CE_NET)
			{
				if(is269Form==1)
				{
					for (int row=12; row<=24; row++)
					{
						sheet.Cells[row,3].Value = 0;
						sheet.Cells[row,4].Value = 0;
					}
				}
				else
				{
					for (int row=12; row<=18; row++)
					{
						sheet.Cells[row,3].Value = null;						
					}
				}

                
				foreach (DataRowView row in dvFDPIR_NET)
				{
			    
				 // Here is 269S mapping for Program FDPIR-NET
					if(is269Form==1)
					{
						switch(row[colFDPIR_CE_NET_FormCellId].ToString().Substring(12).ToUpper())
						{
							case "10H.3":	sheet.Cells[12,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10A.3":	sheet.Cells[13,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10B.3":	sheet.Cells[19,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10C.3":	sheet.Cells[20,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10E.3":	sheet.Cells[21,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10F.3":	sheet.Cells[22,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10G.3":	sheet.Cells[23,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10I.3":	sheet.Cells[24,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
						}
					}
					// Here is 425 mapping for Program FDPIR-NET
					else
					{
						switch(row[colFDPIR_CE_NET_FormCellId].ToString().Substring(11).ToUpper())
						{
							case "10D.1":	sheet.Cells[12,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10J.1":	sheet.Cells[14,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10E.1":	sheet.Cells[15,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10F.1":	sheet.Cells[16,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10G.1":	sheet.Cells[17,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10H.1":	sheet.Cells[18,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10G.3":	sheet.Cells[23,3].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;							
						}
					}
				}
                // Here is 269S mapping for Program FDPIR-CE
				if(is269Form==1)
				{
					foreach (DataRowView row in dvFDPIR_CE)
					{
						switch(row[colFDPIR_CE_NET_FormCellId].ToString().Substring(12).ToUpper())
						{
							case "10H.3":	sheet.Cells[12,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10A.3":	sheet.Cells[13,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10B.3":	sheet.Cells[19,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10C.3":	sheet.Cells[20,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10E.3":	sheet.Cells[21,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10F.3":	sheet.Cells[22,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10G.3":	sheet.Cells[23,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
							case "10I.3":	sheet.Cells[24,4].Value = Convert.ToInt64(row[colFDPIR_CE_NET_CellValue]);
								break;
						}
					}
				}

				 // Here is 269S and do calculate the value of 25th column
				if(is269Form==1)
				{
					if (Convert.ToInt64(sheet.Cells[13,3].Value) == 0)
						sheet.Cells[25,3].Value = 0;
					else
						sheet.Cells[25,3].Value = Convert.ToDouble(sheet.Cells[20,3].Value) / Convert.ToDouble(sheet.Cells[13,3].Value);

					if (Convert.ToInt64(sheet.Cells[13,4].Value) == 0)
						sheet.Cells[25,4].Value = 0;
					else
						sheet.Cells[25,4].Value = Convert.ToDouble(sheet.Cells[20,4].Value) / Convert.ToDouble(sheet.Cells[13,4].Value);
				}
			}

		return true;
		}

/// <summary>
/// Get Region Total for programs FDPIR or FDPIR-NET or FDPIR-CE
/// </summary>
/// <param name="dsFDPIR">DataSet</param>
/// <param name="regionId">string </param>
/// <param name="regionName">string</param>
/// <param name="regionShortName">string </param>
/// <param name="reportDate">string</param>
/// <param name="reportTime">string</param>
		private void GenerateRegionTotals(DataSet dsFDPIR,
			                              string regionId, string regionName, string regionShortName, 
										  string reportDate, string reportTime,int is269Form)
		{
			string regionCaption = "Region:  " + regionName ;
			string worksheetName = regionShortName + " Total";

			dsFDPIR.Tables[0].DefaultView.RowFilter = "RegionId = " + regionId;
			DataView dvFDPIR = dsFDPIR.Tables[0].DefaultView;
            //We will show FDPIR-CE and FDPIR-NET besides FDPIR
			if (showFDPIR_CE_NET)
			{
				if(is269Form==1)
				{
					DataView dvFDPIR_CE = new DataView(dsFDPIR.Tables[1]);
					DataView dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);
					dvFDPIR_CE.RowFilter = "RegionId = " + regionId + " AND ProgramId = 'FDPIR-CE'";
					dvFDPIR_NET.RowFilter = "RegionId = " + regionId + " AND ProgramId = 'FDPIR-NET'";

					if ((dvFDPIR.Count > 0) || (dvFDPIR_CE.Count > 0) || (dvFDPIR_NET.Count > 0))
						BindData(regionCaption, worksheetName, reportDate, reportTime, 
							dvFDPIR, dvFDPIR_CE, dvFDPIR_NET, SQL_TOTAL,is269Form);
				}
				else
				{					
					DataView dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);					
					dvFDPIR_NET.RowFilter = "RegionId = " + regionId + " AND ProgramId in ('FDPIR-NET', 'FDPIR-NT-2YR')";
					if ((dvFDPIR.Count > 0) || (dvFDPIR_NET.Count > 0))
						BindData(regionCaption, worksheetName, reportDate, reportTime, 
							dvFDPIR, null, dvFDPIR_NET, SQL_TOTAL,is269Form);
				}
			}
			//We will only show FDPIR program
			else
			{
				if (dvFDPIR.Count > 0)
					BindData(regionCaption, worksheetName, reportDate, reportTime, 
					         dsFDPIR.Tables[0].DefaultView, null, null, SQL_TOTAL,is269Form);
			}
		}

		/// <summary>
		/// Get US Data 
		/// </summary>
		/// <param name="reportDate">string </param>
		/// <param name="reportTime">string </param>
		
		private void GenerateUSTotals(string reportDate, string reportTime, int is269Form)
		{

           //set Location='ALL' and call POutputReportSNFA039R1 stored procedure to get the data
			DataSet dsFDPIR = GetFDPIRData("ALL", SQL_TOTAL,is269Form);
           //We will show FDPIR-CE and FDPIR-NET besides FDPIR
			if (showFDPIR_CE_NET)
			{

				if (is269Form==1)
				{
					DataView dvFDPIR_CE = new DataView(dsFDPIR.Tables[1]);
					DataView dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);
					//Filter Dataset based on ProgramID
					dvFDPIR_CE.RowFilter = "ProgramId = 'FDPIR-CE'";
					dvFDPIR_NET.RowFilter = "ProgramId = 'FDPIR-NET'";
					//If Programs FDPIR or FDPIR_NET or FDPIR_CE has records
					//we will call bindData function to put the data into the excel file
					if ((dsFDPIR.Tables[0].DefaultView.Count > 0) || 
						(dvFDPIR_CE.Count > 0) || (dvFDPIR_NET.Count > 0))
						BindData("ALL", "U.S. Total", reportDate, reportTime, 
							dsFDPIR.Tables[0].DefaultView, dvFDPIR_CE, dvFDPIR_NET, SQL_TOTAL,is269Form);
				}
				else
				{					
					DataView dvFDPIR_NET = new DataView(dsFDPIR.Tables[1]);
					//Filter Dataset based on ProgramID					
					dvFDPIR_NET.RowFilter = "ProgramId in ('FDPIR-NET', 'FDPIR-NT-2YR')";
					//If Programs FDPIR or FDPIR_NET has records
					//we will call bindData function to put the data into the excel file
					if ((dsFDPIR.Tables[0].DefaultView.Count > 0) ||  (dvFDPIR_NET.Count > 0))
						BindData("ALL", "U.S. Total", reportDate, reportTime, 
							dsFDPIR.Tables[0].DefaultView, null, dvFDPIR_NET, SQL_TOTAL,is269Form);
				}
			}
			//We will only show FDPIR program
			else
			{
                //If Program FDPIR has records
				//we will call bindData function to get the data and put it inot the excel file
				if (dsFDPIR.Tables[0].DefaultView.Count > 0)
					BindData("ALL", "U.S. Total", reportDate, reportTime, 
					         dsFDPIR.Tables[0].DefaultView, null, null, SQL_TOTAL,is269Form);
			}
		}
        
        /// <summary>
        /// Get regionName based on Region ID
        /// </summary>
        /// <param name="dtRegion">DataTable</param>
        /// <param name="regionId">String </param>
        /// <returns></returns>
		private string GetRegionName(DataTable dtRegion, string regionId)
		{
			string RegionName = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == regionId)
					{
						RegionName = dtRegion.Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}

		/// <summary>
		/// Get Region short Name based on RegionID
		/// </summary>
		/// <param name="dtRegion">DataTable</param>
		/// <param name="regionId">string </param>
		/// <returns></returns>
		private string GetRegionShortName(DataTable dtRegion, string regionId)
		{
			string Name = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == regionId)
					{
						Name = dtRegion.Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}


		/// <summary>
		/// Get State Short Name based on StateID
		/// </summary>
		/// <param name="dsState">DataSet</param>
		/// <param name="stateId">String </param>
		/// <returns></returns>
		private string GetStateAbbr(DataSet dsState, string stateId)
		{
			for (int i = 0; i < dsState.Tables[0].Rows.Count; i++)
			{
				if (Convert.ToInt32(dsState.Tables[0].Rows[i][3].ToString()) ==
					Convert.ToInt32(stateId))
				{
					return dsState.Tables[0].Rows[i][4].ToString();
				}
			}

			return "";
		}
			

		/// <summary>
		/// Create an excel sheet and format its style.
		/// </summary>
		/// <returns>SAWorkSheet</returns>
		private SAWorksheet createOneSheet() 
		{

			if (worksheetNameArray.Count > 1 ) 
				xlApp.Worksheets[worksheetNameArray.Count-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 
			sheet.ShowGridlines = 0;

			/*
			 * Re-initialize new worksheet
			 */
			sheet.Cells[2,1].Value = "";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[5,1].Value = "";
			sheet.Cells[6,1].Value = "";
			if(is269==1)
			{
				for (int row=12; row<=25; row++)
				{
					//sheet.Cells[row,2].Value = 0;
					sheet.Cells[row,3].Value = "";
					sheet.Cells[row,4].Value = "";
				}
                for (int row = 12; row <= 24; row++)
                sheet.Cells[row,2].Value = 0;
                  
			}
			else
			{
				for (int row=12; row<=18; row++)
				{
					sheet.Cells[row,2].Value = "";
					sheet.Cells[row,3].Value = "";
					//sheet.Cells[row,4].Value = "";
				}
			}

			return sheet; 
		}
		
		protected override void GetTimeList() 
		{

		}


		protected override void GetLocationList() 
		{

		}
	}
}