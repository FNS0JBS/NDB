using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;

namespace Ndb8.Business 
{

	public class NdbSNCT025R1 : NdbReport 
	{
		string errorString = "There is no data for the selected criteria.";
		int reportYear, monthCount;	
		protected string[] timeArray;
	    string CYMonthStart, CYMonthEnd;			
		private string sqlTime, sqlLocation, agencyId;		
		int worksheetCount;			
		SAWorksheet sheet;
		private string GetData,DataAvailabilty,GetDataoldversion;
		DataSet dataSRoldversion;
		DataSet dataSR;
							
		
		public NdbSNCT025R1() 
		{
			this.ReportName = "SNCT025R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			string sql,Region, State, WorksheetName,StateId,Statename,sql1;
			int timeStrYear;
			
			string ElementListcheck = "(8001,8002,8034,8003,8004,8005,8006,8007,8008)"; 

			sql = "SELECT RegionId, Name, Shortname from TRegion where regionid <> -1";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("SNCT025R1", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				int cutoffFY = cutoffYear;
				if (cutoffMonth >= 10) cutoffFY++;

				reportYear = timeStrYear;

				if (reportYear == cutoffFY)
				{
					/*
					 * If the report year is the current fiscal year,
					 * then run report up to the current cutoff month.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = cutoff;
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

			FYHeader = "FISCAL YEAR " + reportYear.ToString();
			sqlTime = "FiscalYear = " + reportYear + " and cymonth between " + CYMonthStart + " and " + CYMonthEnd;

			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT025R1.xlsx", false);


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			//now
			if (locationStr == "X")
			{
				for(int i=0;i<dtRegion.Rows.Count;i++)
				{
					string RegionId = dtRegion.Rows[i][0].ToString();
					string RegionShortname = dtRegion.Rows[i][2].ToString();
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
						//WorksheetName = WorksheetName;
						string sqlstate = GetAgencyId(reportYear,sqlTime,sqlLocation);
						SqlDataReader drAP = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlTime,sqlLocation));
						while (drAP.Read()) 
						{

							agencyId = drAP["AgencyId"].ToString();
							sqlLocation = " and StateId = " + StateId + "and AgencyId = " + agencyId;
							BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								StateId,ElementList,ElementListcheck);
						}						
					}
					//
					//	Region Total
					//
						
					sqlLocation = " and RegionId = " + RegionId;
					WorksheetName = RegionShortname;
					State = "";StateId = "";
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear,agencyId, 
						StateId,ElementList,ElementListcheck);
										
				}
				//
				// US Total
				//
				
				sqlLocation = "";
				WorksheetName = "US";
				//Region = "National Total";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear,agencyId, 
					StateId,ElementList,ElementListcheck);
							
								
			}//loop ends for X.
			
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				//*********
				//	 * Region
				//	 ********
				
				Region = GetRegionName(dtRegion, locationStr);
				Region = "Region:  " + Region.Replace(" Region", "");
                 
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
					string sqlstate = GetAgencyId(reportYear,sqlTime,sqlLocation);
					SqlDataReader drAP = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlTime,sqlLocation));
					while (drAP.Read()) 
					{

						agencyId = drAP["AgencyId"].ToString();
						sqlLocation = " and StateId = " + StateId + "and AgencyId = " + agencyId;
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
							StateId,ElementList,ElementListcheck);
					}				
					
				}
				//
				//  Region Total
				//
					
				sqlLocation = " and RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dtRegion, locationStr);
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear,agencyId, 
					StateId,ElementList,ElementListcheck);
							
				//
				// US Total
				//
					
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear,agencyId, 
					StateId,ElementList,ElementListcheck);
					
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
				string RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				Region = "Region:  " + Region.Replace(" Region", "");
				string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
				State = "State Name:  " + dsState.Tables[0].Rows[0][3].ToString();
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
				StateId = dsState.Tables[0].Rows[0][5].ToString();
				//
				//	State 
				//
				sqlLocation = " and StateId = " + locationStr ;
				string sqlstate = GetAgencyId(reportYear,sqlTime,sqlLocation);
				SqlDataReader drAP = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlTime,sqlLocation));
				while (drAP.Read()) 
				{

					agencyId = drAP["AgencyId"].ToString();
                    sqlLocation = " and StateId = " + locationStr + "and AgencyId = " + agencyId;
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,ElementList,ElementListcheck);
				}

				//
				//	Region Total
				//
				
				sqlLocation = " and RegionId = " + RegionId;
				WorksheetName = RegionShortname;
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,ElementList,ElementListcheck);
				
				//
				// US Total
				//
					
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,ElementList,ElementListcheck);
			}
			else 
			{	//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,ElementList,ElementListcheck);
			}
			       
		
			if (worksheetCount == 0)
			{
				sheet= xlApp.Worksheets[1];
				sheet.Cells.MergeCells(6,1,1,3);
				sheet.Cells[6,1].Value = errorString;
				sheet.Cells[6,1].Format.Font.Bold = 2;
				sheet.Cells[6,1].Format.Font.Color = 255;
				            				
				sheet.Cells[4,6].Value = FYHeader;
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
				
		private string GetAgencyId(int reportYear,string sqlTime,string sqlLocation)
		{
			StringBuilder sqlAgency = new StringBuilder(@"select distinct Rtrim(Agencyid) AgencyId from s1.dbo.TMeasure008$reportYear$  
                                                    where $sqlTime$ $sqlLocation$");
			sqlAgency=sqlAgency.Replace("$reportYear$",reportYear.ToString());
			sqlAgency=sqlAgency.Replace("$sqlTime$",sqlTime);
            sqlAgency=sqlAgency.Replace("$sqlLocation$",sqlLocation);
			return sqlAgency.ToString();
		}

		private string Getsqloldversion(string sqlTime, string sqlLocation,string WorksheetName, 
			string FYHeader, string Region, string State, string agencyId)
		{
			StringBuilder sqlSR = new StringBuilder(@"
Select A.Cymonth,Monthname,Max(E1) as E1, Max(E2) as E2,(E3 + E4) as Sumvalue ,Max(E5) as E5,
Max(E6) as E6,Max(E7) as E7,Max(E8) as E8 $state7$--,A.AgencyID,A.Name,A.DistributionAgencyId,A.Letterofcreditnumber 	
from 
(
Select M.Cymonth,'*'+M.Monthname Monthname,Max(E1) as E1, 
Max(E2) as E2, Max(E3) as E3, Max(E4) as E4,Max(E5) as E5,
Max(E6) as E6,Max(E7) as E7,Max(E8) as E8 $state1$--,M.AgencyID,M.Name,M.DistributionAgencyId,M.Letterofcreditnumber(1)				
				from 
				(
				Select New1.Cymonth, New1.Monthname,
				CASE WHEN New1.ElementId = 8001 THEN CellValue ELSE 0 END AS E1,
				CASE WHEN New1.ElementId = 8002 THEN CellValue ELSE 0 END AS E2,
				CASE WHEN New1.ElementId = 8003 THEN CellValue ELSE 0 END AS E3,
                CASE WHEN New1.ElementId = 8004 THEN CellValue ELSE 0 END AS E4,
				CASE WHEN New1.ElementId = 8005 THEN CellValue ELSE 0 END AS E5,
                CASE WHEN New1.ElementId = 8006 THEN CellValue ELSE 0 END AS E6,
                CASE WHEN New1.ElementId = 8007 THEN CellValue ELSE 0 END AS E7,
                CASE WHEN New1.ElementId = 8008 THEN CellValue ELSE 0 END AS E8 
                                $state2$--,New2.AgencyId,TDA.DistributionAgencyId,TA.Name,LOC.Letterofcreditnumber(2)
				
				 from  
				(Select T1.cymonth,T1.Monthname,T3.Elementid from 
				(Select cymonth,Datename(month,description) Monthname from Tcymonth where 
                 $sqlTime$ ) T1 
				Cross join  
				(Select elementid from Telement where elementid in (8001,8002,8003,8004,8005,8006,8007,8008) ) T3 
				) New1 
				Left join 
				(Select Tm.cymonth,sum(tm.cellvalue) Cellvalue,Tm.elementid 
                $state3$--,Tm.AgencyId (3)
				from S1.dbo.TMeasure008 TM where Tm.elementid in (8001,8002,8003,8004,8005,8006,8007,8008) and 
				$sqlTime$  $sqlLocation$                               
			    group by Tm.cymonth,Tm.elementid
                $state4$--,Tm.AgencyId(4)
                ) New2  
                on New1.cymonth = New2.cymonth and 
				New1.elementid = New2.elementid
                               
                              $state5$ -- inner join TDistributionAgency TDA on New2.AgencyId = TDA.AgencyId 	(5)
                               -- inner join TAgency TA on TDA.AgencyID = TA.AgencyId 
                               -- LEFT JOIN TLETTEROFCREDIT LOC ON TDA.AgencyId = LOC.AgencyId
                               --                    AND LOC.ProgramId = 'CSFP'
                               --                    AND New2.CYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd				
				) M 
				Group by M.cymonth,M.Monthname $state6$--,M.AgencyId,M.Name,M.DistributionAgencyId,M.Letterofcreditnumber(6)
) A
group by A.Cymonth,Monthname,A.E3,A.E4 $state8$--,A.AgencyID,A.Name,A.DistributionAgencyId,A.Letterofcreditnumber 	
order by A.Cymonth asc				
                 ");

			sqlSR = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sqlSR = sqlSR.Replace("$sqlTime$",sqlTime);
			//if (sqlLocation != "") 
			sqlSR = sqlSR.Replace("$sqlLocation$",sqlLocation);
			if (sqlLocation.IndexOf("State") >= 0) 
			{
				sqlSR = sqlSR.Replace("$state1$",",M.AgencyID,M.Name,M.DistributionAgencyId,M.Letterofcreditnumber,M.ProgramId");
				sqlSR = sqlSR.Replace("$state2$",",New2.AgencyId,New2.ProgramId,TDA.DistributionAgencyId,TA.Name,LOC.Letterofcreditnumber");
				sqlSR = sqlSR.Replace("$state3$",",Tm.AgencyId,Tm.ProgramId");
				sqlSR = sqlSR.Replace("$state4$",",Tm.AgencyId,Tm.ProgramId");
				sqlSR = sqlSR.Replace("$state5$"," inner join TDistributionAgency TDA on New2.AgencyId = TDA.AgencyId  " + 
					" and New2.Programid=TDA.PROGRAMID inner join TAgency TA on TDA.AgencyID = TA.AgencyId  " + 
					" LEFT JOIN TLETTEROFCREDIT LOC ON TDA.AgencyId = LOC.AgencyId " + 
					" AND LOC.ProgramId = 'CSFP' " + 
					" AND New2.CYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd ");

				sqlSR = sqlSR.Replace("$state6$",",M.AgencyId,M.Name,M.DistributionAgencyId,M.Letterofcreditnumber,M.ProgramId");
				sqlSR = sqlSR.Replace("$state7$",",A.AgencyID,A.Name,A.DistributionAgencyId,A.Letterofcreditnumber,A.ProgramId");
				sqlSR = sqlSR.Replace("$state8$",",A.AgencyID,A.Name,A.DistributionAgencyId,A.Letterofcreditnumber,A.ProgramId");

			}
			else 
			{
				sqlSR = sqlSR.Replace("$state1$","");
				sqlSR = sqlSR.Replace("$state2$","");
				sqlSR = sqlSR.Replace("$state3$","");
				sqlSR = sqlSR.Replace("$state4$","");
				sqlSR = sqlSR.Replace("$state5$","");
				sqlSR = sqlSR.Replace("$state6$","");
				sqlSR = sqlSR.Replace("$state7$","");
				sqlSR = sqlSR.Replace("$state8$","");
			}

			return sqlSR.ToString();
					
		}

		

		private string Getsql(string sqlTime, string sqlLocation,string WorksheetName, 
			string FYHeader, string Region, string State, string agencyId)
		{
			StringBuilder sqlSR = new StringBuilder(@"Select M.Cymonth,'*'+M.Monthname Monthname,Max(E1) as E1, Max(E2) as E2, Max(E3) as E3, Max(E4) as E4,Max(E5) as E5,
Max(E6) as E6,Max(E7) as E7 $state1$--,M.AgencyID,M.Name,M.DistributionAgencyId, M.Letterofcreditnumber,M.ProgramId(1)				
				from 
				(
				Select New1.Cymonth, New1.Monthname,
				CASE WHEN New1.ElementId = 8001 THEN CellValue ELSE 0 END AS E1,
				CASE WHEN New1.ElementId = 8002 THEN CellValue ELSE 0 END AS E2,
				CASE WHEN New1.ElementId = 8034 THEN CellValue ELSE 0 END AS E3,
				CASE WHEN New1.ElementId = 8005 THEN CellValue ELSE 0 END AS E4,
                CASE WHEN New1.ElementId = 8006 THEN CellValue ELSE 0 END AS E5,
                CASE WHEN New1.ElementId = 8007 THEN CellValue ELSE 0 END AS E6,
                CASE WHEN New1.ElementId = 8008 THEN CellValue ELSE 0 END AS E7 
                                $state2$--,New2.AgencyId,TDA.DistributionAgencyId,TA.Name,LOC.Letterofcreditnumber,New2.ProgramId(2)
				
				 from  
				(Select T1.cymonth,T1.Monthname,T3.Elementid from 
				(Select cymonth,Datename(month,description) Monthname from Tcymonth where 
                 $sqlTime$ ) T1 
				Cross join  
				(Select elementid from Telement where elementid in (8001,8002,8034,8005,8006,8007,8008) ) T3 
				) New1 
				Left join 
				(Select Tm.cymonth,sum(tm.cellvalue) Cellvalue,Tm.elementid 
                $state3$--,Tm.AgencyId,Tm.ProgramId (3)
				from S1.dbo.TMeasure008 TM where Tm.elementid in (8001,8002,8034,8005,8006,8007,8008) and 
				$sqlTime$  $sqlLocation$                               
			    group by Tm.cymonth,Tm.elementid
                $state4$--,Tm.AgencyId,Tm.ProgramId(4)
                ) New2  
                on New1.cymonth = New2.cymonth and 
				New1.elementid = New2.elementid
                               
                              $state5$ -- inner join TDistributionAgency TDA on New2.AgencyId = TDA.AgencyId 	(5)
                               -- and New2.Programid=TDA.PROGRAMID  inner join TAgency TA on TDA.AgencyID = TA.AgencyId 
                               -- LEFT JOIN TLETTEROFCREDIT LOC ON TDA.AgencyId = LOC.AgencyId
                               --                    AND LOC.ProgramId = 'CSFP'
                               --                    AND New2.CYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd				
				) M 
				Group by M.cymonth,M.Monthname $state6$--,M.AgencyId,M.Name,M.DistributionAgencyId,M.Letterofcreditnumber,M.ProgramId(6)
				Order by M.cymonth Asc");

			sqlSR = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sqlSR = sqlSR.Replace("$sqlTime$",sqlTime);
			//if (sqlLocation != "") 
			sqlSR = sqlSR.Replace("$sqlLocation$",sqlLocation);
			if (sqlLocation.IndexOf("State") >= 0) 
			{
				sqlSR = sqlSR.Replace("$state1$",",M.AgencyID,M.Name,M.DistributionAgencyId,M.Letterofcreditnumber,M.ProgramId");
				sqlSR = sqlSR.Replace("$state2$",",New2.AgencyId,TDA.DistributionAgencyId,TA.Name,LOC.Letterofcreditnumber,New2.ProgramId");
				sqlSR = sqlSR.Replace("$state3$",",Tm.AgencyId,Tm.ProgramId");
				sqlSR = sqlSR.Replace("$state4$",",Tm.AgencyId,Tm.ProgramId");
				sqlSR = sqlSR.Replace("$state5$"," inner join TDistributionAgency TDA on New2.AgencyId = TDA.AgencyId  " + 
					" and New2.Programid=TDA.PROGRAMID inner join TAgency TA on TDA.AgencyID = TA.AgencyId  " + 
					" LEFT JOIN TLETTEROFCREDIT LOC ON TDA.AgencyId = LOC.AgencyId " + 
					" AND LOC.ProgramId = 'CSFP' " + 
					" AND New2.CYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd ");

				sqlSR = sqlSR.Replace("$state6$",",M.AgencyId,M.Name,M.DistributionAgencyId,M.Letterofcreditnumber,M.ProgramId");

			}
			else 
			{
				sqlSR = sqlSR.Replace("$state1$","");
				sqlSR = sqlSR.Replace("$state2$","");
				sqlSR = sqlSR.Replace("$state3$","");
				sqlSR = sqlSR.Replace("$state4$","");
				sqlSR = sqlSR.Replace("$state5$","");
				sqlSR = sqlSR.Replace("$state6$","");
			}

			return sqlSR.ToString();
					
		}

		private string Getsqlcheck(string sqlTime, string sqlLocation,string WorksheetName, 
			string FYHeader, string Region, string State, string ElementListcheck)
		{
			string sqlSRcheck = 		
				"Select sum(cellvalue) Cellvalue from $DB$.dbo.TMeasure008 TM where Tm.elementid in " +  
				ElementListcheck + 
				" and TM." + sqlTime;
			if (sqlLocation != "")
				sqlSRcheck += sqlLocation;
			sqlSRcheck = sqlSRcheck.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlSRcheck.ToString();
		}

		
		private void BindData(string sqlTime, string sqlLocation, string WorksheetName, 
			string FYHeader, string Region, string State, int reportYear, string agencyid, 
			string StateId,string ElementList, string ElementListcheck)
		{
			string[] monthAbbrv = new string[] {"October","November","December","January","February","March",
												   "April","May","June","July","August","September"};
			double[] A = new double[12];
			double[] B = new double[12];
			double[] C = new double[12];
			double[] D = new double[12];
			double[] E = new double[12];
			double[] Tot = new double[12];
			double[] cal1 = new double[12];
			double[] cal2 = new double[12];
			double[] cal3 = new double[12];
			double[] cal4 = new double[12];
			double[] cal5 = new double[12];
            			
			//string GetData,DataAvailabilty,GetDataoldversion;
			if (reportYear > 1997) 
			{
				GetData = Getsql(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State,agencyid);
				dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData);	
			}
			else 
			{
				GetDataoldversion = Getsqloldversion(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State,agencyid);
				dataSRoldversion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDataoldversion);
				
			}										
			
            DataAvailabilty = Getsqlcheck(sqlTime, sqlLocation,WorksheetName, FYHeader,  Region,  State, ElementListcheck);
			DataSet dataSRcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, DataAvailabilty);			
						
			if (dataSRcheck.Tables[0].Rows[0][0] != DBNull.Value)
			{
				worksheetCount++;
				sheet = createOneSheet();
				if (sqlLocation.IndexOf("State") >= 0)
				sheet.Name= WorksheetName + "("+agencyId+")";
				else sheet.Name= WorksheetName;
				// Report Header:	
				sheet.Cells[2,1].Value = Region;
				sheet.Cells[3,1].Value = State;
				sheet.Cells[4,6].Value = FYHeader;
				if (sqlLocation.IndexOf("State") >= 0)
				{
					if (reportYear > 1997)
					{
						if (dataSR.Tables[0].Rows.Count > 0)
						{
							sheet.Cells[4,10].Value = "LOC:";
							sheet.Cells[4,11].Value = dataSR.Tables[0].Rows[0]["Letterofcreditnumber"];
                            //sheet.Cells[4,3].Value = dataSR.Tables[0].Rows[0]["DistributionAgencyId"] + " - " + dataSR.Tables[0].Rows[0]["Name"];
                            using (NdbSNCT002R1 fc = new NdbSNCT002R1())
                            {
                                sheet.Cells[4, 3].Value = fc.GetSoldToCodeBYDAId(reportYear, dataSR.Tables[0].Rows[0]["DistributionAgencyId"].ToString()) + " - " + dataSR.Tables[0].Rows[0]["Name"];
                            }
						}
					}
					else 
					{
						sheet.Cells[4,10].Value = "LOC:";
						sheet.Cells[4,11].Value = dataSRoldversion.Tables[0].Rows[0]["Letterofcreditnumber"];
						sheet.Cells[4,3].Value = dataSRoldversion.Tables[0].Rows[0]["DistributionAgencyId"] + " - " + dataSRoldversion.Tables[0].Rows[0]["Name"];
					}

				}
				else 
				{
					sheet.Cells[4,1].Value = "";
					sheet.Cells[4,10].Value = "";
					sheet.Cells[4,11].Value = "";
					sheet.Cells[4,3].Value = "";

				}
				sheet.Cells[1,11].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,11].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

				for (int i=0; i<monthCount; i++)
				{
					sheet.Cells[28+i,1].Value = monthAbbrv[i];
					sheet.Cells[28+i,9].Value = monthAbbrv[i];
				}
				if (reportYear > 1997)
				{
					for (int i=0;i<dataSR.Tables[0].Rows.Count;i++)
					{
						sheet.Cells[i+9,1].Value = dataSR.Tables[0].Rows[i]["Monthname"];
						sheet.Cells[i+9,3].Value = dataSR.Tables[0].Rows[i]["E1"];//col 1
						sheet.Cells[i+9,4].Value = dataSR.Tables[0].Rows[i]["E2"];//col 2
						sheet.Cells[i+9,5].Value = dataSR.Tables[0].Rows[i]["E3"];//col 3
						sheet.Cells[i+9,6].Value = dataSR.Tables[0].Rows[i]["E4"];//col 4
						sheet.Cells[i+9,7].Value = dataSR.Tables[0].Rows[i]["E5"];//col 5
						sheet.Cells[i+9,8].Value = dataSR.Tables[0].Rows[i]["E6"];//col 6
						sheet.Cells[i+28,10].Value = dataSR.Tables[0].Rows[i]["E7"];//part 2 col 6

						A[i] = Convert.ToInt32(sheet.Cells[i+9,3].Value);
						B[i] = Convert.ToInt32(sheet.Cells[i+9,4].Value);
						C[i] = Convert.ToInt32(sheet.Cells[i+9,5].Value);
						D[i] = Convert.ToInt32(sheet.Cells[i+9,6].Value);
						E[i] = Convert.ToInt32(sheet.Cells[i+9,7].Value);
						Tot[i] = Convert.ToInt32(sheet.Cells[i+9,8].Value);

                        cal1[i] = (Tot[i]>0)?(A[i]/Tot[i])*100:0;
						cal2[i] = (Tot[i]>0)?(B[i]/Tot[i])*100:0;
						cal3[i] = (Tot[i]>0)?(C[i]/Tot[i])*100:0;
						cal4[i] = (Tot[i]>0)?(D[i]/Tot[i])*100:0;
						cal5[i] = (Tot[i]>0)?(E[i]/Tot[i])*100:0;

						sheet.Cells[i+28,3].Value = cal1[i];//Part 2 col1
						sheet.Cells[i+28,4].Value = cal2[i];//Part 2 col2
						sheet.Cells[i+28,5].Value = cal3[i];//Part 2 col3
						sheet.Cells[i+28,6].Value = cal4[i];//Part 2 col4
						sheet.Cells[i+28,7].Value = cal5[i];//Part 2 col5				    
						
					}
				}
				else 
				{
					for (int i=0;i<dataSRoldversion.Tables[0].Rows.Count;i++)
					{
						sheet.Cells[i+9,1].Value = dataSRoldversion.Tables[0].Rows[i]["Monthname"];
						sheet.Cells[i+9,3].Value = dataSRoldversion.Tables[0].Rows[i]["E1"];
						sheet.Cells[i+9,4].Value = dataSRoldversion.Tables[0].Rows[i]["E2"];
						sheet.Cells[i+9,5].Value = dataSRoldversion.Tables[0].Rows[i]["Sumvalue"];
						sheet.Cells[i+9,6].Value = dataSRoldversion.Tables[0].Rows[i]["E5"];
						sheet.Cells[i+9,7].Value = dataSRoldversion.Tables[0].Rows[i]["E6"];
						sheet.Cells[i+9,8].Value = dataSRoldversion.Tables[0].Rows[i]["E7"];
						sheet.Cells[i+28,10].Value = dataSRoldversion.Tables[0].Rows[i]["E8"];

						A[i] = Convert.ToInt32(sheet.Cells[i+9,3].Value);
						B[i] = Convert.ToInt32(sheet.Cells[i+9,4].Value);
						C[i] = Convert.ToInt32(sheet.Cells[i+9,5].Value);
						D[i] = Convert.ToInt32(sheet.Cells[i+9,6].Value);
						E[i] = Convert.ToInt32(sheet.Cells[i+9,7].Value);
						Tot[i] = Convert.ToInt32(sheet.Cells[i+9,8].Value);

						cal1[i] = (Tot[i]>0)?(A[i]/Tot[i])*100:0;
						cal2[i] = (Tot[i]>0)?(B[i]/Tot[i])*100:0;
						cal3[i] = (Tot[i]>0)?(C[i]/Tot[i])*100:0;
						cal4[i] = (Tot[i]>0)?(D[i]/Tot[i])*100:0;
						cal5[i] = (Tot[i]>0)?(E[i]/Tot[i])*100:0;

						sheet.Cells[i+28,3].Value = cal1[i];//Part 2 col1
						sheet.Cells[i+28,4].Value = cal2[i];//Part 2 col2
						sheet.Cells[i+28,5].Value = cal3[i];//Part 2 col3
						sheet.Cells[i+28,6].Value = cal4[i];//Part 2 col4
						sheet.Cells[i+28,7].Value = cal5[i];//Part 2 col5	
					}

				}				
			}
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
			
			sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,47,11);
			sheet.ShowGridlines = 0;
			//SetFooter(sheet);
			return sheet; 
		}

		public void SetFooter(SAWorksheet sheet)
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized for Release.";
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
