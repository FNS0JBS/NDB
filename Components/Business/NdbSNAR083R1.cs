using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;

namespace Ndb8.Business 
{

	public class NdbSNAR083R1 : NdbReport 
	{
		string errorString = "There is no data for the selected criteria.";
		int reportYear, reportYearActual, monthCount;	
		protected string[] timeArray;
		string CYMonthStart, CYMonthEnd;			
		private string sqlTime, sqlLocation, sqlLocation30d,agencyId;		
		int worksheetCount;			
		SAWorksheet sheet;
		private int countnew;
		private string RegionId;
				
		DataSet dataSR6, dataSR630d;
		const int SQL_INDV_SA_RO = 0;
		const int SQL_STATE_TOTAL = 1;
		const int SQL_INDV_RO = 2;
		const int SQL_INDV_RO_1 =3;
		const int SQL_INDV_RO_2 = 4;
		const int SQL_INDV_US = 5;
		const int SQL_INDV_US_1 =6;
		const int SQL_INDV_US_2 = 7;
		ArrayList SAArray = new ArrayList();
		
							
		
		public NdbSNAR083R1() 
		{
			this.ReportName = "SNAR083R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			string sql,Region, State, WorksheetName,StateId,Statename,sql1;
			int timeStrYear;
			
			sql = "SELECT RegionId, Name, Shortname from TRegion where regionid <> -1";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("SNAR083R1", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				int cutoffFY = cutoffYear;
				if (cutoffMonth >= 10) cutoffFY++;

				reportYear = timeStrYear;
				reportYearActual = timeStrYear;

				if (reportYear == cutoffFY)
				{
					/*
					 * If the report year is the current fiscal year,
					 * then run report up to the current cutoff month.
					 */
					CYMonthStart = (reportYear-1) + "10";
//					CYMonthEnd = Convert.ToString(Int32.Parse(cutoff)-2);
					CYMonthEnd = Convert.ToString(Int32.Parse(cutoff));
					if (10 <= cutoffMonth)
						monthCount = cutoffMonth - 9;
					else
						monthCount = cutoffMonth + 3;
					DateTime dt = new DateTime(cutoffYear, cutoffMonth, 1);
				}
				else
				{
					/*
					 * If the report year is prior to the current fiscal year,
					 * then run report for all 12 months.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = reportYear + "09";
					monthCount = 12;
				}
			}
			else if (timeStr.Length == 6)//added now
			{
				if ((Convert.ToInt32(timeStr.Substring(4,2))) > 9)
				{
					reportYearActual = Convert.ToInt32(timeStr.Substring(0,4)) ;
					reportYear = Convert.ToInt32(timeStr.Substring(0,4)) + 1;
					int Cymonth = Convert.ToInt32(timeStr.Substring(4,2));
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = timeStr;
					if (10 <= Cymonth)
						monthCount = Cymonth - 9;
					else
						monthCount = Cymonth + 3;
					//monthCount = 12;
				}
				else
				{					
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					reportYearActual = Convert.ToInt32(timeStr.Substring(0,4));
					int Cymonth = Convert.ToInt32(timeStr.Substring(4,2));
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = timeStr;
					if (10 <= Cymonth)
						monthCount = Cymonth - 9;
					else
						monthCount = Cymonth + 3;
					//monthCount = 12;
				}
								  
			}
			string sql2 = "SELECT CYMONTH, UPPER(Datename(month,description)) AS REPORTMONTH  FROM TCYMONTH " + 
                   "WHERE CYMONTH = " + CYMonthEnd;
			DataSet dsmonthname = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2);
            string monthendname = dsmonthname.Tables[0].Rows[0]["REPORTMONTH"].ToString();
			//FYHeader = "FISCAL YEAR : " + reportYear.ToString() + " THRU : " + reportYear.ToString() + " " + monthendname;
            FYHeader = "FISCAL YEAR : " + reportYear.ToString() + " THRU : " + reportYearActual.ToString() + " " + monthendname;
			sqlTime = " forcymonth between " + CYMonthStart + " and " + CYMonthEnd;

			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR083R1.xlsx", false);


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			
			if (locationStr == "X")
			{
				for(int i=0;i<dtRegion.Rows.Count;i++)
				{
					SAArray.Clear();
					RegionId = dtRegion.Rows[i][0].ToString();
					string RegionShortname = dtRegion.Rows[i]["Shortname"].ToString();
					Region = dtRegion.Rows[i][1].ToString();
					Region = "Region:  " + Region.Replace(" Region", "");
					sql1 = "Select stateid,name,shortname from tstate where regionid = " + RegionId;
					DataSet dsState1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql1);

					for (int j=0;j<dsState1.Tables[0].Rows.Count;j++)
					{			
						StateId = dsState1.Tables[0].Rows[j][0].ToString();
						
						WorksheetName = dsState1.Tables[0].Rows[j][2].ToString();
						Statename = dsState1.Tables[0].Rows[j][1].ToString();
						
						State = "State Name: " + Statename;
								
						//
						//	State 
						//
						
						sqlLocation = " and StateId = " + StateId;
						string sqlstate = GetAgencyId(reportYear,sqlLocation,CYMonthStart, CYMonthEnd);
						DataSet drAP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlLocation,CYMonthStart, CYMonthEnd));
						countnew = drAP.Tables[0].Rows.Count;
						//   while (drAP.Read()) 
						for (int k=0;k<countnew;k++)
						{
							agencyId = drAP.Tables[0].Rows[k]["AgencyId"].ToString();
							SAArray.Add(agencyId);
							//WorksheetName = WorksheetName + "("+agencyId+")";
							State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
							sqlLocation = " AgencyId = " + agencyId + " and ";
							sqlLocation30d = " TS1.AgencyId = " + agencyId + " and ";
							State = State + " " + agencyId;
							BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								StateId,sqlLocation30d,countnew,SQL_INDV_SA_RO,RegionId);
						}	
												
						if (countnew > 1)
						{
							sqlLocation = " StateId = " + StateId + " and ";
							sqlLocation30d = " ST.StateId = " + StateId + " and ";
							//WorksheetName += " Total";
							State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
							BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								StateId,sqlLocation30d,countnew,SQL_STATE_TOTAL,RegionId);
						}							
					}
					//
					//	Region Total
					//
					
					sqlLocation = " RegionId = " + RegionId + " and AGENCYID NOT LIKE '%943%' and " ;
					sqlLocation30d = " ST.RegionId = " + RegionId + " and TS1.agencyid not like '%943%' and";					  
					
					WorksheetName = RegionShortname + "_SA";
					State = "";StateId = "";
					Region = Region + " SA TOTAL";
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation30d,countnew,SQL_INDV_RO,RegionId);
					   
					for (int q = 0;q < SAArray.Count;q++)
					{
						string value = SAArray[q].ToString();
				
						if (value.Substring(2,3) == "943")
						{
							Region = Region.Replace("SA","ROAP");
							WorksheetName = RegionShortname + "_RO";
							sqlLocation = " RegionId = " + RegionId + " and AGENCYID LIKE '%943%' and " ;
							sqlLocation30d= " ST.RegionId = " + RegionId + " and TS1.agencyid like '%943%' and";;
							BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								StateId,sqlLocation30d,countnew,SQL_INDV_RO_1,RegionId);
					   
							Region = Region.Replace("ROAP","SA + ROAP");
							WorksheetName = RegionShortname + "_SA+RO";
							sqlLocation = " RegionId = " + RegionId + " and ";
							sqlLocation30d= " ST.RegionId = " + RegionId + " and " ;
							BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								StateId,sqlLocation30d,countnew,SQL_INDV_RO_2,RegionId);
						}
					}
					
				}
				//
				//
				// US Total
				//
				sqlLocation = "" + " AGENCYID  NOT LIKE '%943%' AND ";
				sqlLocation30d = "" + " TS1.AGENCYID  NOT LIKE '%943%' AND ";
				WorksheetName = "US_SA";
				Region = "National SA Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation30d,countnew,SQL_INDV_US,RegionId);

				sqlLocation = "" + " AGENCYID  LIKE '%943%' AND ";
				sqlLocation30d = "" + " TS1.AGENCYID  LIKE '%943%' AND ";
				WorksheetName = "US_RO";
				Region = "National ROAP Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation30d,countnew,SQL_INDV_US_1,RegionId);

				sqlLocation = "" ;
				sqlLocation30d = "" ;
				WorksheetName = "US_SA+RO";
				Region = "National SA+ROAP Totals";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation30d,countnew,SQL_INDV_US_1,RegionId);
							
				
			}//loop ends for X.
			
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				//*********
				//	 * Region
				//	 ********
				
				Region = GetRegionName(dtRegion, locationStr);
				Region = "Region:  " + Region.Replace(" Region", "");
				string RegionId = locationStr;
				sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + locationStr;
				SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
								
				while (drState.Read())
				{				
					
					//	Process individual states within the selected region
					StateId = drState[0].ToString();
					sqlLocation = " and StateId = " + StateId;
					Statename = drState[1].ToString();
										
					State = "State Name:  " + Statename;					
					WorksheetName = drState[2].ToString();
					string sqlstate = GetAgencyId(reportYear,sqlLocation,CYMonthStart,CYMonthEnd);
					DataSet drAP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlLocation,CYMonthStart,CYMonthEnd));
					countnew = drAP.Tables[0].Rows.Count;
					//   while (drAP.Read()) 
					for (int i=0;i<countnew;i++)
					{
						agencyId = drAP.Tables[0].Rows[i]["AgencyId"].ToString();
						SAArray.Add(agencyId);
						//WorksheetName = WorksheetName + "("+agencyId+")";
						State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
						sqlLocation = " AgencyId = " + agencyId + " and ";
						sqlLocation30d = " TS1.AgencyId = " + agencyId + " and ";
						State = State + " " + agencyId;
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
							StateId,sqlLocation30d,countnew,SQL_INDV_SA_RO,RegionId);
					}	
					if (countnew > 1)
					{
						sqlLocation = " StateId = " + StateId + " and ";
						sqlLocation30d = " ST.StateId = " + StateId + " and ";
						//WorksheetName += " Total";
						State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
							StateId,sqlLocation30d,countnew,SQL_STATE_TOTAL,RegionId);
					}	
													
				}
				//
				//  Region Total
				//
					
				sqlLocation = " RegionId = " + RegionId + " and AGENCYID NOT LIKE '%943%' and " ;
				sqlLocation30d = " ST.RegionId = " + RegionId + " and TS1.agencyid not like '%943%' and";					  
				string RegionShortname = GetRegionShortName(dtRegion, locationStr);
				WorksheetName = RegionShortname + "_SA";
				State = "";StateId = "";
				Region = Region + " SA TOTAL";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation30d,countnew,SQL_INDV_RO,RegionId);
					   

				for (int q = 0;q < SAArray.Count;q++)
				{
					string value = SAArray[q].ToString();
				
				if (value.Substring(2,3) == "943")
				  {
					Region = Region.Replace("SA","ROAP");
					WorksheetName = RegionShortname + "_RO";
					sqlLocation = " RegionId = " + RegionId + " and AGENCYID LIKE '%943%' and " ;
					sqlLocation30d= " ST.RegionId = " + RegionId + " and TS1.agencyid like '%943%' and";;
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation30d,countnew,SQL_INDV_RO_1,RegionId);
					   
					Region = Region.Replace("ROAP","SA + ROAP");
					WorksheetName = RegionShortname + "_SA+RO";
					sqlLocation = " RegionId = " + RegionId + " and ";
					sqlLocation30d= " ST.RegionId = " + RegionId + " and " ;
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation30d,countnew,SQL_INDV_RO_2,RegionId);
				  }
			   }
					   
				//
				// US Total
				//
					
					   sqlLocation = "" + " AGENCYID  NOT LIKE '%943%' AND ";
					   sqlLocation30d = "" + " TS1.AGENCYID  NOT LIKE '%943%' AND ";
					   WorksheetName = "US_SA";
					   Region = "National SA Total";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US,RegionId);

					   sqlLocation = "" + " AGENCYID  LIKE '%943%' AND ";
					   sqlLocation30d = "" + " TS1.AGENCYID  LIKE '%943%' AND ";
					   WorksheetName = "US_RO";
					   Region = "National ROAP Total";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US_1,RegionId);

					   sqlLocation = "" ;
					   sqlLocation30d = "" ;
					   WorksheetName = "US_SA+RO";
					   Region = "National SA+ROAP Totals";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US_1,RegionId);
					
			}

				//Location : one State
			else if (Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr.Length) < 4) 
				   {
					   /**********
							* State
							*********/
					   //
					   //	Process the selected individual state
					   //
				
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname, S.StateId FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				Region = "Region:  " + Region.Replace(" Region", "");
					   
				string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
				//State = "State : " + "SA --- " +  dsState.Tables[0].Rows[0][3].ToString();
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
				StateId = dsState.Tables[0].Rows[0][5].ToString();
				//
				//	State 
				//
				sqlLocation = " and StateId = " + locationStr ;
				string sqlstate = GetAgencyId(reportYear,sqlLocation,CYMonthStart,CYMonthEnd);
				DataSet drAP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlLocation,CYMonthStart,CYMonthEnd));
				countnew = drAP.Tables[0].Rows.Count;
				//   while (drAP.Read()) 
				for (int i=0;i<countnew;i++)
				{
					agencyId = drAP.Tables[0].Rows[i]["AgencyId"].ToString();
					SAArray.Add(agencyId);
					// WorksheetName = WorksheetName + "("+agencyId+")";
					State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  dsState.Tables[0].Rows[0][3].ToString():"State : " + "SA --- " +  dsState.Tables[0].Rows[0][3].ToString();						   
					sqlLocation = " AgencyId = '" + agencyId + "' and ";
					sqlLocation30d = " TS1.AgencyId = " + agencyId + " and ";
					State = State + " " + agencyId;
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation30d,countnew,SQL_INDV_SA_RO,RegionId);
				}
				if (countnew > 1)
				{
					sqlLocation = " StateId = " + locationStr + " and ";
					sqlLocation30d = " ST.StateId = " + locationStr + " and ";
					// WorksheetName += " Total";
					State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  dsState.Tables[0].Rows[0][3].ToString():"State : " + "SA --- " +  dsState.Tables[0].Rows[0][3].ToString();						   
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation30d,countnew,SQL_STATE_TOTAL,RegionId);
				}

				//
				//	Region Total
				//
				
				sqlLocation = " RegionId = " + RegionId + " and agencyid not like '%943%' and";	
				sqlLocation30d = " ST.RegionId = " + RegionId + " and TS1.agencyid not like '%943%' and";					  
				WorksheetName = RegionShortname + "_SA";;
				State = "";StateId = "";
				Region = Region + " SA TOTAL";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation30d,countnew,SQL_INDV_RO,RegionId);
					  	   
					   
					   for (int q = 0;q < SAArray.Count;q++)
					   {
						   string value = SAArray[q].ToString();
				
						   if (value.Substring(2,3) == "943")
						   {
							   Region = Region.Replace("SA","ROAP");
							   WorksheetName = RegionShortname + "_RO";
							   sqlLocation = " RegionId = " + RegionId + " and AGENCYID LIKE '%943%' and " ;
							   sqlLocation30d= " ST.RegionId = " + RegionId + " and TS1.agencyid like '%943%' and";;
							   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								   StateId,sqlLocation30d,countnew,SQL_INDV_RO_1,RegionId);
					   
							   Region = Region.Replace("ROAP","SA + ROAP");
							   WorksheetName = RegionShortname + "_SA+RO";
							   sqlLocation = " RegionId = " + RegionId + " and ";
							   sqlLocation30d= " ST.RegionId = " + RegionId + " and " ;
							   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								   StateId,sqlLocation30d,countnew,SQL_INDV_RO_2,RegionId);
						   }
					   }
					   
				
				//
				// US Total
				//
					
					   sqlLocation = "" + " AGENCYID  NOT LIKE '%943%' AND ";
					   sqlLocation30d = "" + " TS1.AGENCYID  NOT LIKE '%943%' AND ";
					   WorksheetName = "US_SA";
					   Region = "National SA Total";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US,RegionId);

					   sqlLocation = "" + " AGENCYID  LIKE '%943%' AND ";
					   sqlLocation30d = "" + " TS1.AGENCYID  LIKE '%943%' AND ";
					   WorksheetName = "US_RO";
					   Region = "National ROAP Total";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US_1,RegionId);

					   sqlLocation = "" ;
					   sqlLocation30d = "" ;
					   WorksheetName = "US_SA+RO";
					   Region = "National SA+ROAP Totals";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US_2,RegionId);
				   }
			else 
			{	//
				// US Total
				//
					   sqlLocation = "" + " AGENCYID  NOT LIKE '%943%' AND ";
					   sqlLocation30d = "" + " TS1.AGENCYID  NOT LIKE '%943%' AND ";
					   WorksheetName = "US_SA";
					   Region = "National SA Total";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US,RegionId);

					   sqlLocation = "" + " AGENCYID  LIKE '%943%' AND ";
					   sqlLocation30d = "" + " TS1.AGENCYID  LIKE '%943%' AND ";
					   WorksheetName = "US_RO";
					   Region = "National ROAP Total";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US_1,RegionId);

					   sqlLocation = "" ;
					   sqlLocation30d = "" ;
					   WorksheetName = "US_SA+RO";
					   Region = "National SA+ROAP Totals";
					   State = "";StateId = "";
				
					   BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						   StateId,sqlLocation30d,countnew,SQL_INDV_US_2,RegionId);
			}
			       
		
			if (worksheetCount == 0)
			{
				sheet= xlApp.Worksheets[1];
				sheet.Cells.MergeCells(6,1,1,3);
				sheet.Cells[6,1].Value = errorString;
				sheet.Cells[6,1].Format.Font.Bold = 2;
				sheet.Cells[6,1].Format.Font.Color = 255;
				            				
				sheet.Cells[3,4].Value = FYHeader;
				sheet.Cells[1,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				for(int row=7; row<=209; row++)
				{
					for(int col=1; col<=15; col++)
					{
						sheet.Cells[row,col].ClearContents();
						sheet.Cells[row, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll, SABorderLineStyle.sadgNone);				
					}
				}
			   			
			}
						
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));
			
			return xlApp;
		}
				
		private string GetAgencyId(int reportYear,string sqlLocation, string CYMonthStart,string CYMonthEnd)
		{
			StringBuilder sqlAgency = new StringBuilder(@"select distinct Rtrim(Agencyid) AgencyId from s1.dbo.TMeasure004   
                                                    where  cymonth between $CYMonthStart$ and $CYMonthEnd$ $sqlLocation$");
			sqlAgency=sqlAgency.Replace("$reportYear$",reportYear.ToString());
			sqlAgency=sqlAgency.Replace("$sqlLocation$",sqlLocation);
			sqlAgency=sqlAgency.Replace("$CYMonthStart$",CYMonthStart);
			sqlAgency=sqlAgency.Replace("$CYMonthEnd$",CYMonthEnd);
			return sqlAgency.ToString();
		}

		private string GetData30d(int reportYear,string sqlTime,string sqlLocation,string CYMonthStart, string CYMonthEnd)
		{
			StringBuilder sqlData = new StringBuilder(@"SELECT CYM.CYMonth, ISNULL(Total.CellValue, '0') Cellvalue 
--IsNull(Convert(Varchar(100),Total.CELLVALUE),'') Cellvalue 
FROM (
SELECT CYMONTH, UPPER(SUBSTRING(Datename(month,description),1,3)) AS REPORTMONTH  FROM TCYMONTH WHERE 
CYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ ) CYM 
left join
(
SELECT  TS1.FORCYMONTH,ISNULL(SUM(TSD.CELLVALUE),0) CELLVALUE 
FROM 
--
(SELECT TMAIN.SUBMISSIONID, TMAIN.FORMID, TMAIN.AGENCYID,TMAIN.PROGRAMID, TMAIN.FORCYMONTH, TMAIN.ONCYMONTH, TMAIN.VERSION, 
TMAIN.SUBMISSIONTYPEID,  TMAIN.REVISION FROM 
TSUBMISSION418 TMAIN INNER JOIN 

(
SELECT AGENCYID, PROGRAMID,VERSION,SubmissionTypeId,FORCYMONTH, MAX(revision) REVISION,ONCYMONTH  
	FROM 		
			(	
SELECT   TM1.SUBMISSIONID,TM1.AGENCYID,TM1.FORMID,TM1.PROGRAMID,TM1.SubmissionTypeId,TM1.FORCYMONTH,TM1.VERSION,TM1.REVISION REVISION, MAX (TM1.ONCYMONTH ) ONCYMONTH
FROM 
(SELECT TS1.SUBMISSIONID,TS1.AGENCYID,TS1.FORMID,TS1.PROGRAMID,TST.SubmissionTypeId,TS1.FORCYMONTH,TS1.ONCYMONTH,TS1.VERSION,MAX(REVISION) REVISION 
FROM dbo.TSubmission418 TS1
INNER JOIN dbo.TSubmissionType TST ON TS1.SubmissionTypeId = TST.SubmissionTypeId 
WHERE TS1.FormId = '418' AND TS1.PROGRAMID='CN' AND TS1.StatusId = 'P' --and TS1.agencyid = $agencyId$--'3691701' --AGENCYID1(1)
and TS1.forcymonth between $CYMonthStart$ AND $CYMonthEnd$ --(TIME1)
and TST.SubmissionTypeweight = '1'
group by TS1.SUBMISSIONID,TS1.AGENCYID,TS1.FORMID,TS1.PROGRAMID,TST.SubmissionTypeId,TS1.FORCYMONTH,TS1.ONCYMONTH,TS1.VERSION) 
TM1 		
				
GROUP BY  TM1.SUBMISSIONID,TM1.AGENCYID,TM1.FORMID,TM1.PROGRAMID,TM1.SubmissionTypeId,TM1.FORCYMONTH,TM1.VERSION,TM1.REVISION
	               )  AS T1
	GROUP BY AGENCYID, PROGRAMID,VERSION,SubmissionTypeId,FORCYMONTH, ONCYMONTH 
)
TS 
ON  TMAIN.AGENCYID=TS.AGENCYID AND TMAIN.FORCYMONTH=TS.FORCYMONTH AND TMAIN.ONCYMONTH=TS.ONCYMONTH 
AND TMAIN.REVISION=TS.REVISION AND TMAIN.PROGRAMID=TS.PROGRAMID AND TMAIN.VERSION=TS.VERSION  
AND TMAIN.SUBMISSIONTYPEID=TS.SUBMISSIONTYPEID 
) 
--
TS1 
INNER  JOIN TAGENCY AG ON AG.AGENCYID =TS1.AGENCYID
INNER  JOIN TSTATE ST ON ST.STATEID =AG.STATEID
INNER JOIN TSUBMISSIONDATA418 TSD ON TS1.SUBMISSIONID = TSD.SUBMISSIONID --AND TSD.FORMID = TS.FORMID 
WHERE   $sqlLocation$ 
 TS1.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ --(TIME2)
  AND TSD.FORMID = '418' 
 and (TSD.FORMCELLID LIKE '%19.A' or TSD.FORMCELLID LIKE '%19.B')
and TS1.submissiontypeid <> 'estimate'  

GROUP BY  TS1.FORCYMONTH ) Total 
on CYM.CYMONTH = Total.FORCYMONTH 
ORDER BY CYM.CYMONTH 
");

			sqlData = sqlData.Replace("$CYMonthStart$",CYMonthStart);
			sqlData = sqlData.Replace("$CYMonthEnd$",CYMonthEnd);
			sqlData = sqlData.Replace("$sqlTime$",sqlTime);
			sqlData = sqlData.Replace("$sqlLocation$",sqlLocation);
			return sqlData.ToString();
		}

		private string GetData90d(int reportYear,string sqlTime,string sqlLocation,string CYMonthStart, string CYMonthEnd)
		{
			StringBuilder sqlData = new StringBuilder(@"
			SELECT CYM.CYMonth, CYM.REPORTMONTH, IsNull(Convert(Varchar(100),M.Cellvalue),0) Cellvalue 
			FROM 
			(
			SELECT CYMONTH, UPPER(SUBSTRING(Datename(month,description),1,3)) AS REPORTMONTH  FROM TCYMONTH WHERE 
			CYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ 
			) CYM 
			LEFT JOIN 
			(
			select FORCYMONTH,SUM(CELLVALUE) CELLVALUE 
			from fgetrecentsubmission('418',$CYMonthStart$,$CYMonthEnd$) TF 
			where $sqlLocation$                --AgencyId in  '0191501 ' and 
			(FORMCELLID LIKE '%19.A' OR FORMCELLID LIKE '%19.B')
			AND $sqlTime$                             --FORCYMONTH BETWEEN 200110 AND 200209 
			and submissiontypeid not in ('estimate', '30D') 
			GROUP BY FORCYMONTH 
			) M 
			ON CYM.CYMONTH = M.FORCYMONTH   
			ORDER BY CYM.CYMonth");

			sqlData = sqlData.Replace("$CYMonthStart$",CYMonthStart);
			sqlData = sqlData.Replace("$CYMonthEnd$",CYMonthEnd);
			sqlData = sqlData.Replace("$sqlTime$",sqlTime);
			sqlData = sqlData.Replace("$sqlLocation$",sqlLocation);
			return sqlData.ToString();
		}

		
		
		

		private void BindData(string sqlTime, string sqlLocation, string WorksheetName, 
			string FYHeader, string Region, string State, int reportYear, string agencyid, 
			string StateId,string sqlLocation30d,int countnew,int sqlType,string RegionId)
	
		{
	
			switch(sqlType)
			{
				case SQL_INDV_SA_RO:
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;
				case SQL_STATE_TOTAL:			
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;
				case SQL_INDV_RO:			
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;	
				case SQL_INDV_RO_1:
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;
				case SQL_INDV_RO_2:
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;
				case SQL_INDV_US:			
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;
				case SQL_INDV_US_1:
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;
				case SQL_INDV_US_2:
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData90d(reportYear,sqlTime,sqlLocation,CYMonthStart,CYMonthEnd));
					dataSR630d = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData30d(reportYear,sqlTime,sqlLocation30d,CYMonthStart,CYMonthEnd));
					break;
		

			}			    
			
			/*DataAvailabilty = Getsqlcheck(sqlTime, sqlLocation,WorksheetName, FYHeader,  Region,  State, ElementListcheck);
			DataSet dataSRcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, DataAvailabilty);			*/
			//if (dataSR3.Tables[0].Rows[0][0] != DBNull.Value || dataSR6.Tables[0].Rows[0][0] != DBNull.Value)				
			//{
			worksheetCount++;
			sheet = createOneSheet();
				
			if (sqlType == SQL_INDV_SA_RO) sheet.Name = WorksheetName + "("+agencyId+")";
			else if (sqlType == SQL_STATE_TOTAL) sheet.Name = WorksheetName + " Total";	
			else sheet.Name= WorksheetName;

	
			// Report Header:	
			sheet.Cells[2,1].Value = Region;
			sheet.Cells[3,1].Value = State;
			sheet.Cells[3,4].Value = FYHeader;
				
			sheet.Cells[1,10].Value = "Date: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			sheet.Cells[2,10].Value = "Time: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");				
				
			for (int i=0;i<dataSR6.Tables[0].Rows.Count;i++)
			{
				sheet.Cells[i+9,1].Value = dataSR6.Tables[0].Rows[i]["REPORTMONTH"];
				sheet.Cells[i+9,3].Value = Convert.ToDecimal(dataSR630d.Tables[0].Rows[i]["Cellvalue"]);
				sheet.Cells[i+9,6].Value = Convert.ToDecimal(dataSR6.Tables[0].Rows[i]["Cellvalue"]);											
			}
			//formula to empty the last column when no month is there in 1st col.
            //for (int i=0;i<14;i++)
            //{
            //    if (Convert.ToString(sheet.Cells[i+9,1].Value) == "") 
            //    {sheet.Cells[i+9,9].Value = "";}
            //}
			
			
		}
	
			
			
		private string GetRegionName(DataTable dtRegion, string RegionId)
		{
			string RegionName = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == RegionId)
					{
						RegionName = dtRegion.Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}


		private string GetRegionShortName(DataTable dtRegion, string RegionId)
		{
			string Name = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == RegionId)
					{
						Name = dtRegion.Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}
			
		private SAWorksheet createOneSheet() 
		{

			if (worksheetCount > 1 ) 
				xlApp.Worksheets[1].Copy();
		
			SAWorksheet sheet = xlApp.Worksheets[worksheetCount];			
			
			//sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,32,11);
			sheet.ShowGridlines = 0;
			//SetFooter(sheet);

			
			return sheet; 
		}

		public void SetFooter(SAWorksheet sheet)
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.CenterFooter = "&8Page &P of &N";
		}
				
		protected override void GetTimeList() 
		{		
		}

		protected override void GetLocationList() 
		{		
		}
	}
}
