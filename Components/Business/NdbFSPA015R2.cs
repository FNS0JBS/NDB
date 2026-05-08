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

	public class NdbFSPA015R2 : NdbReport 
	{
		const string BENEFIT_TYPE_COUPON_TOTALS = "Coupon Issuance Totals";
		const string BENEFIT_TYPE_NONCOUPON_TOTALS = "Noncoupon Issuance Totals";
		const string BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS = "Coupon & Noncoupon Issuance Totals";
		string errorString = "There is no data for the selected criteria.";

		//Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();

		//int DataColumnNumber = 6;
		//string timeList;
		protected string[] timeArray;
		string CYMonthStart, CYMonthEnd;
        int FiscalYear;
		int MonthCount;
        int splitYear = 2015;
		string ProgramIdList,AgencyId,newvar;
		private string sqlTime, sqlLocation;
		DataSet dsCoupon, dsNonCoupon;
		//int couponReportCount, nonCouponReportCount;
		int WorksheetMaxCount;
		string[] WorksheetNames;
		int worksheetCount,count;
		private string Agency;
		string ReportingPoint;
		//private int index = 0;
		SAWorksheet sheet,sheet1,sheet2,sheet3,sheet4,sheet5,sheet6,sheet7;
		private DataSet dataDR,dataIS;
		string sql;
		
		
		//int[] one = new int[100];
		private DataSet datatotal1,datatotal2,datatotal3,datatotal4,datatotal5,datatotal6,datatotal7,datatotal8,datatotal9;
		private DataSet datatotal10,datatotal11,datatotal12,datatotal13,datatotal14,datatotal15,datatotal16,datatotal17,datatotal18;
		private DataSet datatotalnoncoup1,datatotalnoncoup2,datatotalnoncoup3,datatotalnoncoup4,datatotalnoncoup5,datatotalnoncoup6,datatotalnoncoup7,datatotalnoncoup8,datatotalnoncoup9;
		private DataSet datatotalnoncoup10,datatotalnoncoup11,datatotalnoncoup12,datatotalnoncoup13,datatotalnoncoup14,datatotalnoncoup15,datatotalnoncoup16,datatotalnoncoup17,datatotalnoncoup18;

        
		
		public NdbFSPA015R2() 
		{
			this.ReportName = "FSPA015R2";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			string sql, Region, State, WorksheetName,sql1;

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			int reportYear = Convert.ToInt32(timeStr.Substring(0,4));
			
			if (timeStr.Length == 4)
			{
				CYMonthStart = (reportYear-1) + "10";
				CYMonthEnd = reportYear.ToString() + "09";
				MonthCount = 12;
				FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
                FiscalYear = reportYear;
			}
			else if (timeStr.Length == 6)
			{
				if ((Convert.ToInt32(timeStr.Substring(4,2))) > 9)
				{
					CYMonthStart = (reportYear) + "10";
					MonthCount = Convert.ToInt32(timeStr.Substring(4,2)) - 9;
					reportYear = Convert.ToInt32(timeStr.Substring(0,4)) + 1;
					int fiscalyear = Convert.ToInt32(timeStr.Substring(0,4));
					string MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
					FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + MonthAbbr + " " + fiscalyear.ToString();
                    FiscalYear = reportYear+1;
				}
				else
				{
					CYMonthStart = (reportYear - 1) + "10";
					MonthCount = 3 + Convert.ToInt32(timeStr.Substring(4,2));
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					string MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
					FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + MonthAbbr + " " + reportYear.ToString();
                    FiscalYear = reportYear;
				}

				CYMonthEnd = timeStr;
			}
			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "'";

			ProgramIdList = GetProjectList();
			//For showing the dataset in Excel sheet:
			if ((Convert.ToInt32(CYMonthEnd.Substring(4,2)) > 9))
			{
				count = Convert.ToInt32(CYMonthEnd.Substring(4,2)) - 9;
			}
			else
			{
				count = Convert.ToInt32(CYMonthEnd.Substring(4,2)) + 3;
			}
			xlApp = new SAExcelApplication();
            if (FiscalYear < splitYear)
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA015R2.xlsx", false);
            }
            else
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA015R2AfterFY15.xlsx", false);
            }


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			//now 
			if (locationStr == "X")
			{
				WorksheetMaxCount = 5000;
				WorksheetNames = new string [WorksheetMaxCount];

				//
				//	Process the selected individual state
				//
				//sql = "SELECT RegionId, Name, Shortname from TRegion";
				//DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				//DataTable dtRegion = dsRegion.Tables[0];             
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
						string StateId = dsState1.Tables[0].Rows[j][0].ToString();
						string sql2 = "SELECT DISTINCT RTRIM(AgencyId),RTrim(substring(Agencyid,1,2) + '-' + substring(Agencyid,3,3) + '-' + substring(Agencyid,6,2)) " + 
							"FROM $DB$.dbo.TMeasure032 " + 
							"where " + sqlTime + " and StateId = " +  StateId;
						sql2 = sql2.Replace("$DB$",SqlAccess.SqlDB_Analysis);
						DataSet dataRP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2);
						int cntvalue = dataRP.Tables[0].Rows.Count;
						WorksheetName = dsState1.Tables[0].Rows[j][2].ToString();
						State = "State: " + dsState1.Tables[0].Rows[j][1].ToString();
						//loop for each agencyid - here for each agencyid, u need to call the BindData method.
						if (dataRP.Tables[0].Rows.Count > 0)
						{
							newvar = dataRP.Tables[0].Rows[0][0].ToString();//The first agencyId
							for(int k=0;k<dataRP.Tables[0].Rows.Count;k++)
							{
								AgencyId = dataRP.Tables[0].Rows[k][0].ToString();
								Agency = "Agencyid = '" + AgencyId +"' ";
								ReportingPoint = "Reconciliation Point : " + dataRP.Tables[0].Rows[k][1].ToString();
								sqlLocation = Agency;
								newvar = dataRP.Tables[0].Rows[0][0].ToString();//The first agencyId
								dsCoupon = GetProgramsByBenefitType(true, locationStr,CYMonthStart, CYMonthEnd);
								dsNonCoupon = GetProgramsByBenefitType(false, locationStr,CYMonthStart, CYMonthEnd);
								BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
							}
 			
							//
							//	State Total
							//
							ReportingPoint = "";//This is to empty the showing of Reconciliation Point: ---.
							sqlLocation = "StateId = " + StateId;
							WorksheetName = WorksheetName + " Total";
							dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
							dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
							BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
						}
					}
						
					//
					//	Region Total
					//
					ReportingPoint = "";//This is to empty the showing of Reconciliation Point: ---.
					sqlLocation = "RegionId = " + RegionId;
					WorksheetName = RegionShortname;
					State = "";
					dsCoupon = GetProgramsByBenefitType(true, RegionId, CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, RegionId, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}
				//
				// US Total
				//
				ReportingPoint = "";
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			
		
						
			}//loop ends for X.
               
				//Location : When u select a specific Reporting Point. 
			else if (Convert.ToInt32(locationStr.Length) > 4)
			{
				WorksheetMaxCount = 5000;
				WorksheetNames = new string [WorksheetMaxCount];
				
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname, A.AgencyId, S.Stateid, " + 
					"RTrim(substring(Agencyid,1,2) + '-' + substring(Agencyid,3,3) + '-' + substring(Agencyid,6,2)) " + 
					"FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId " +  
					"inner join TAgency A on S.shortname = A.state where A.AgencyId = " + "'" + locationStr + "'";
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				string RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				Region = "Region:  " + Region.Replace(" Region", "");
				string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
				State = "State:  " + dsState.Tables[0].Rows[0][3].ToString();
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
				AgencyId = dsState.Tables[0].Rows[0][5].ToString();
				ReportingPoint = "Reconciliation Point : " + dsState.Tables[0].Rows[0][7].ToString();
				string StateId = dsState.Tables[0].Rows[0][6].ToString();
				//now
				newvar = locationStr;
				sqlLocation = "AgencyId = " + "'" + locationStr + "'";
				dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

				//
				//	State Total
				//
				ReportingPoint = "";//This is to empty the showing of Reconciliation Point: ---.
				sqlLocation = "StateId = " + StateId;
				WorksheetName = WorksheetName + " Total";
				dsCoupon = GetProgramsByBenefitType(true, StateId, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, StateId, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
	
				//
				//	Region Total
				//
				ReportingPoint = "";//This is to empty the showing of Reconciliation Point: ---.
				sqlLocation = "RegionId = " + RegionId;
				WorksheetName = RegionShortname;
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, RegionId, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, RegionId, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

				//
				// US Total
				//
				ReportingPoint = "";
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}

				//Location : one State
			else if (Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr.Length) < 4) 
			{
				/**********
					 * State
					 *********/
				WorksheetMaxCount = 5000;
				WorksheetNames = new string [WorksheetMaxCount];

				//
				//	Process the selected individual state
				//
				
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				string RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				Region = "Region:  " + Region.Replace(" Region", "");
				string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
				State = "State:  " + dsState.Tables[0].Rows[0][3].ToString();
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();

				//Reporting point
				sql1 = "SELECT DISTINCT RTrim(AgencyId),RTrim(substring(Agencyid,1,2) + '-' + substring(Agencyid,3,3) + '-' + substring(Agencyid,6,2))  " + 
					   " FROM $DB$.dbo.TMeasure032 " + 
					   "where " + sqlTime + " and StateId = " +  locationStr;	
				sql1 = sql1.Replace("$DB$",SqlAccess.SqlDB_Analysis);
	
				DataSet dataRP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql1);
				int cntvalue = dataRP.Tables[0].Rows.Count;
				//loop for each agencyid - here for each agencyid, u need to call the BindData method.
				if (dataRP.Tables[0].Rows.Count > 0)
				{
					newvar = dataRP.Tables[0].Rows[0][0].ToString();//The first agencyId
					for(int i=0;i<dataRP.Tables[0].Rows.Count;i++)
					{
						AgencyId = dataRP.Tables[0].Rows[i][0].ToString();
						Agency = "Agencyid = '" + AgencyId +"' ";
						ReportingPoint = "Reconciliation Point : " + dataRP.Tables[0].Rows[i][1].ToString();
						sqlLocation =  Agency;
						newvar = dataRP.Tables[0].Rows[0][0].ToString();//The first agencyId
						dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
						dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
						BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
					}
 			
					//
					//	State Total
					//
					ReportingPoint = "";//This is to empty the showing of Reconciliation Point: ---.
					sqlLocation = "StateId = " + locationStr;
					WorksheetName = WorksheetName + " Total";
					dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
	
					//
					//	Region Total
					//
					ReportingPoint = "";//This is to empty the showing of Reconciliation Point: ---.
					sqlLocation = "RegionId = " + RegionId;
					WorksheetName = RegionShortname;
					State = "";
					dsCoupon = GetProgramsByBenefitType(true, RegionId, CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, RegionId, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

					//
					// US Total
					//
					ReportingPoint = "";
					sqlLocation = "";
					WorksheetName = "US";
					Region = "National Total";
					State = "";
					dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}
				
			}
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				/**********
					 * Region
					 *********/
				WorksheetMaxCount = 5000;
				WorksheetNames = new string [WorksheetMaxCount];
				Region = GetRegionName(dtRegion, locationStr);
				Region = "Region:  " + Region.Replace(" Region", "");
                 
				sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + locationStr;
				SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
								
				while (drState.Read())
				{
					string sql2 = "SELECT DISTINCT RTRIM(AgencyId),RTrim(substring(Agencyid,1,2) + '-' + substring(Agencyid,3,3) + '-' + substring(Agencyid,6,2)) " + 
						" FROM $DB$.dbo.TMeasure032 " + 
						"where " + sqlTime + " and StateId = " +  drState[0].ToString();
					sql2 = sql2.Replace("$DB$",SqlAccess.SqlDB_Analysis);
					string StateId = drState[0].ToString();
					DataSet dataAG = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2);
					int cntvalue = dataAG.Tables[0].Rows.Count;
					for(int i=0;i<dataAG.Tables[0].Rows.Count;i++)
					{
						AgencyId = dataAG.Tables[0].Rows[i][0].ToString();
						Agency = "Agencyid = '" + AgencyId +"' ";
						ReportingPoint = "Reconciliation Point : " + dataAG.Tables[0].Rows[i][1].ToString();
						sqlLocation = Agency;
						newvar = dataAG.Tables[0].Rows[0][0].ToString();//The first agencyId
						State = "State:  " + drState[1].ToString();
						WorksheetName = drState[2].ToString();
						dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
						dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
						BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
					}
				
					//
					//	Process individual states within the selected region
					//
					ReportingPoint = "";
					sqlLocation = "StateId = " + StateId;
					State = "State:  " + drState[1].ToString();
					WorksheetName = drState[2].ToString() + " Total";
					dsCoupon = GetProgramsByBenefitType(true, StateId, CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, StateId, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
					
				}

				//
				//  Region Total
				//
				ReportingPoint = "";
				sqlLocation = "RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dtRegion, locationStr);
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

			
				//
				// US Total
				//
				ReportingPoint = "";
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}	
			else
			{
				/**********
					 * US
					 *********/
				//WorksheetMaxCount = 500;
				WorksheetMaxCount = 500;
				WorksheetNames = new string [WorksheetMaxCount];
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}
             
			
			
			if (worksheetCount == 0)
			{
				sheet= xlApp.Worksheets[1];
				sheet.Cells.MergeCells(6,1,1,3);
				sheet.Cells[6,1].Value = errorString;
				sheet.Cells[6,1].Format.Font.Bold = 2;
				sheet.Cells[6,1].Format.Font.Color = 255;
				            				
				sheet.Cells[4,8].Value = FYHeader;
				sheet.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				for(int row=7; row<=101; row++)
				{
					for(int col=1; col<=19; col++)
					{
						sheet.Cells[row,col].ClearContents();
					}
				}
			   			
			}
						
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			return xlApp;
		}

		private void BindByBenefitType(string sqlTime, string sqlLocation, 
			string WorksheetName, string FYHeader, 
			string Region, string State)
		{
			string sqlBenefitType, BenefitType, ProgramId;
			string CouponProgIdList, NonCouponProgIdList;
			
			CouponProgIdList = "";
			NonCouponProgIdList = "";

			/*
			 * Retrieve data for Food Stamp (Coupon) Benefit Type (FS)
			 */

            if (FiscalYear < splitYear)
            {
                for (int i = 0; i < dsCoupon.Tables[0].Rows.Count; i++)
                {
                    DataRow dr = dsCoupon.Tables[0].Rows[i];
                    sqlBenefitType = "ProgramId = '" + dr[0].ToString() + "'";
                    ProgramId = dr[0].ToString();
                    CouponProgIdList += "'" + ProgramId + "',";
                    //BenefitType retrieves the Description of the project:
                    BenefitType = dr[1].ToString();
                    if (State != "")
                    {
                        string StateId = sqlLocation.Substring(sqlLocation.Length - 2);
                    }
                    BindDataFSP(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, BenefitType, ProgramId, "", count, CYMonthEnd, Agency, ReportingPoint, AgencyId);
                }
            }
			/*
			 * Retrieve data for Non-Coupon Benefit Types (CA, EB, FP)
			 */
			for (int i=0; i < dsNonCoupon.Tables[0].Rows.Count; i++)
			{
				DataRow dr = dsNonCoupon.Tables[0].Rows[i];
				sqlBenefitType = "ProgramId = '" + dr[0].ToString() + "'";
				ProgramId = dr[0].ToString();
				NonCouponProgIdList += "'" + ProgramId + "',";
				BenefitType = dr[1].ToString();
				if (State != "")
				{
					string StateId = sqlLocation.Substring(sqlLocation.Length-2);
					
				}
				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, BenefitType, ProgramId,"",count,CYMonthEnd,Agency,ReportingPoint,AgencyId);
			}

			if (CouponProgIdList != "")
				CouponProgIdList = CouponProgIdList.Substring(0, CouponProgIdList.Length-1);
			if (NonCouponProgIdList != "")
				NonCouponProgIdList = NonCouponProgIdList.Substring(0, NonCouponProgIdList.Length-1);
            
			//If more than one individual Non-Coupon Benefit Type is applicable, retrieve data for 
			//combined NON-COUPON TOTALS:
		
			//if (nonCouponReportCount > 1)
			if (dsNonCoupon.Tables[0].Rows.Count > 0)
			{
				ProgramId = "";
				//sqlBenefitType = "ProgramId IN (SELECT ProgramId FROM TProgram WHERE BenefitID IN ('CA','EB','FP')) ";
				sqlBenefitType = "ProgramId IN (" + NonCouponProgIdList + ") ";
				BenefitType = BENEFIT_TYPE_NONCOUPON_TOTALS;
				BindDataNonCoupTotal(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, BenefitType, ProgramId,"",count,CYMonthEnd,Agency,ReportingPoint,AgencyId);
			}
			
			// If both Coupon and Non-Coupon Benefit Types are applicable, retrieve data for this combination.
			//COUPON AND NON-COUPON TOTALS:
			//if ((couponReportCount > 0) && (nonCouponReportCount > 0))
            if (FiscalYear < 2013)
            {
                if ((dsCoupon.Tables[0].Rows.Count > 0) && (dsNonCoupon.Tables[0].Rows.Count > 0))
                {
                    ProgramId = "";
                    //sqlBenefitType = "ProgramId IN (SELECT ProgramId FROM TProgram WHERE BenefitID IN ('CA','EB','FP','FS')) ";
                    //sqlBenefitType = "ProgramId IN (" + CouponProgIdList + "," + NonCouponProgIdList + ") ";
                    BenefitType = BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS;
                    BindDataCoupandNoncoup(WorksheetName, FYHeader, Region, State, BenefitType, ProgramId, "", count, CYMonthEnd, Agency, ReportingPoint, AgencyId);
                }
            }
		}
	
				
		/*public string Getsql(string sqlBenefitType,string sqlLocation,string CYMonthEnd)
		{
			string sqlDR =  "SELECT CYM.elementid, ISNULL(M.CellValue, '0'), M.CellValue " + 
				"FROM (SELECT elementid FROM Telement WHERE (ElementId = 32001 or elementid = 32002)) CYM " + 
				"LEFT JOIN (SELECT elementid,SUM(CELLVALUE) AS CELLVALUE FROM $DB$.dbo.TMEASURE32 WHERE CYMONTH = " + CYMonthEnd +  
				" AND (ElementId = 32001 or elementid = 32002) and programid = 'fsp.fspo1.fs' "; //AND " + sqlBenefitType;
			if (sqlLocation != "") 	
				sqlDR += " AND " + sqlLocation;
			sqlDR += " GROUP BY elementid ) M ON CYM.elementid = M.elementid ORDER BY CYM.elementid";
			sqlDR = sqlDR.Replace("$DB$",SqlAccess.SqlDB_Analysis);
			return sqlDR.ToString();

		}*/
		//try newly
		public string Getsql(string sqlLocation, string sqlTime, string ElementId)
		{
			if (sqlLocation.IndexOf("Agency") >= 0) 
			{
				sql = "Select Elementid,  Max(Cellvalue) AS AgencyMax " + 
					"from $DB$.dbo.TMeasure032 " + 
					"Where ElementId = " + ElementId;
				if (sqlLocation != "") 
					sql += " and " + sqlLocation ;
				sql += " and " + sqlTime + " Group by AgencyId, Elementid ";
				sql = sql.Replace("$DB$",SqlAccess.SqlDB_Analysis);
				return sql.ToString();
			}
			if (sqlLocation.IndexOf("State") >= 0) 
			{
				sql = "Select StateId , sum(T.cellvalue) StateSum " + 
					"From " + 
					"(Select distinct  StateId,AgencyId, Max(CellValue) CellValue " + 
					"from $DB$.dbo.TMeasure032 Where " + 
					"ElementId = " + ElementId;
				if (sqlLocation != "") 
					sql += "and " + sqlLocation;
				sql += "and " + sqlTime +  "group by StateId, AgencyId) AS T " + 
					" group by StateId";
				sql = sql.Replace("$DB$",SqlAccess.SqlDB_Analysis);
				return sql.ToString();
			}
			if (sqlLocation.IndexOf("Region") >= 0) 
			{
				sql = "Select RegionId , sum(T.cellvalue) RegionSum " + 
					"From " + 
					"(Select distinct  RegionId,StateId,AgencyId, Max(CellValue) CellValue " + 
					"from $DB$.dbo.TMeasure032 Where " + 
					"ElementId = " + ElementId;
				if (sqlLocation != "") 
					sql += "and " + sqlLocation; 
					sql += "and " + sqlTime +  "group by RegionId,StateId, AgencyId " + 
					") AS T " + 
					"group by RegionId";
				sql = sql.Replace("$DB$",SqlAccess.SqlDB_Analysis);
				return sql.ToString();
			}
			if (sqlLocation == "")
			{
				sql = "Select  elementid,sum(T.cellvalue) RegionSum " + 
					"From " + 
					"( " + 
					"Select distinct  RegionId,StateId,AgencyId, elementid, Max(CellValue) CellValue " + 
					"from $DB$.dbo.TMeasure032 " + 
					"Where " + 
					"ElementId = " + ElementId + 
					" and " + sqlTime +  
					"group by RegionId,StateId,AgencyId , elementid" + 
					") AS T group by elementid" ;
				sql = sql.Replace("$DB$",SqlAccess.SqlDB_Analysis);
				return sql.ToString();
			}
			return sql.ToString();
		}
			//finish here
		
		public string Getsqlfsp(string sqlBenefitType, string sqlTime, string sqlLocation, 
			string WorksheetName, string FYHeader, string Region, 
			string State, string BenefitType, string ProgramId, string LOC,int count,string CYMonthEnd,
			string ReportingPoint,string Agency,string AgencyId,string ElementId)
		{
			string sqlSR = "Select New1.Cymonth,DATENAME(month,New1.Month),New1.Elementid, " + 
				"Cellvalue = case when New2.cellvalue is NUll then 0 else New2.cellvalue End from " + 
				"(select T1.cymonth,T1.Month,T3.Elementid from " +  
				"(Select cymonth,DESCRIPTION AS MONTH from Tcymonth where " + 
				sqlTime + ") T1 cross join " +  
				"(Select elementid from Telement where elementid in " + 
				ElementId +  
				") T3 ) New1 left join " + 
				"(Select Tm.cymonth,sum(tm.cellvalue) Cellvalue,Tm.elementid " + 
				"from $DB$.dbo.TMeasure032 TM where Tm.elementid in " + ElementId + " and " + 
				"TM." + sqlTime + " and " + sqlBenefitType; 
			if (sqlLocation != "")
				sqlSR += " and " + sqlLocation;
			sqlSR += " and Tm.IsSystemestimate <> 1 GROUP BY Tm.cymonth,Tm.elementid) New2 " + 
				"on New1.cymonth = New2.cymonth and " + 
				"New1.elementid = New2.elementid " + 
				"order by New1.elementid,New1.cymonth ASC";
			sqlSR = sqlSR.Replace("$DB$",SqlAccess.SqlDB_Analysis);
			
			return sqlSR.ToString();//Imp
		}
		public string Getsqlfspcheck(string sqlBenefitType, string sqlTime, string sqlLocation, 
			string WorksheetName, string FYHeader, string Region, 
			string State, string BenefitType, string ProgramId, string LOC,int count,string CYMonthEnd,
			string ReportingPoint,string Agency,string AgencyId,string ElementId)
		{
			string sqlSRcheck = 
				"Select sum(cellvalue) Cellvalue from $DB$.dbo.TMeasure032 TM where Tm.elementid in " + 
				ElementId + 
				"and TM." + sqlTime;
			if (sqlLocation != "")
				sqlSRcheck += " and " + sqlLocation;
			sqlSRcheck += " and TM.Issystemestimate <> 1 and " + sqlBenefitType;
            sqlSRcheck = sqlSRcheck.Replace("$DB$",SqlAccess.SqlDB_Analysis);
			return sqlSRcheck.ToString();
		}
        
		public string Getsqlnonfspcheck(string sqlBenefitType, string sqlTime, string sqlLocation, 
			string WorksheetName, string FYHeader, string Region, 
			string State, string BenefitType, string ProgramId, string LOC,int count,string CYMonthEnd,
			string ReportingPoint,string Agency,string AgencyId,string ElementId)
		{
			string sqlSRcheck = 
				"Select sum(cellvalue) Cellvalue from $DB$.dbo.TMeasure032 TM where Tm.elementid in " + 
				ElementId + 
				"and TM." + sqlTime;
			if (sqlLocation != "")
				sqlSRcheck += " and " + sqlLocation;
			sqlSRcheck += " and TM.Issystemestimate <> 1 and programid = " + ProgramId;
			sqlSRcheck = sqlSRcheck.Replace("$DB$",SqlAccess.SqlDB_Analysis);
			return sqlSRcheck.ToString();
		}
		
		private void BindDataFSP(string sqlBenefitType, string sqlTime, string sqlLocation, 
			string WorksheetName, string FYHeader, string Region, 
			string State, string BenefitType, string ProgramId, string LOC,int count,string CYMonthEnd,
			string ReportingPoint,string Agency,string AgencyId)
		{
			dataDR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsql(sqlLocation,sqlTime,"32001"));
			dataIS = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsql(sqlLocation,sqlTime,"32002"));
			DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfsp(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32003,32009,32015,32021,32027,32033,32039,32045,32051,32057,32063,32069,32075,32081,32087,32093,32099,32105)"));
			//This dataset retrieves either Null or a value. If its Null, then we dont need to show the worksheet since it retrieves all 0's there.
			DataSet dataSRcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32003,32009,32015,32021,32027,32033,32039,32045,32051,32057,32063,32069,32075,32081,32087,32093,32099,32105)"));
			
			//To create the 1st worksheet for FSP 1st col Auth Doc:	
			if (dataSRcheck.Tables[0].Rows[0][0] != DBNull.Value)
			{	
				worksheetCount++;
				//WorksheetNames[worksheetCount] = WorksheetName;
				
				sheet = createOneSheet();
				
				if (sqlLocation.IndexOf("Agency") >= 0) 
				{
				sheet.Name= WorksheetName + "(" + AgencyId + "-" + "Auth Doc" + ")";
				}
				else 
				{
				sheet.Name= WorksheetName + "(" + "Auth Doc" + ")";	
				}
							
				// Report Header
				sheet.Cells[2,1].Value = Region;
				sheet.Cells[3,1].Value = State;
				sheet.Cells[4,1].Value = Agency;
				sheet.Cells[3,8].Value = "Authorization Document";//BenefitType;
				sheet.Cells[4,8].Value = FYHeader;
				sheet.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				if(dataDR.Tables[0].Rows.Count>0)	
				  sheet.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
				if(dataIS.Tables[0].Rows.Count>0)
				   sheet.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
				for(int i=0;i<dataSR.Tables[0].Rows.Count;i++)
				{
					if (i < (count * 1))
					{
						sheet.Cells[(9-(count*0))+i,1].Value = dataSR.Tables[0].Rows[i][1];
						sheet.Cells[(9-(count*0))+i,2].Value = dataSR.Tables[0].Rows[i][3];
					
					}
					else if ((i < (count * 2)) && (i >= (count * 1)))
					{
						sheet.Cells[(9-(count*1))+i,3].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 3)) && (i >= (count * 2)))
					{
						sheet.Cells[(9-(count*2))+i,5].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 4)) && (i >= (count * 3)))
					{
						sheet.Cells[(9-(count*3))+i,8].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 5)) && (i >= (count * 4)))
					{
						sheet.Cells[(9-(count*4))+i,10].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 6)) && (i >= (count * 5)))
					{
						sheet.Cells[(9-(count*5))+i,11].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 7)) && (i >= (count * 6)))
					{
						sheet.Cells[(9-(count*6))+i,12].Value = dataSR.Tables[0].Rows[i][3];
					}
			
					//2nd section
					else if ((i < (count * 8)) && (i >= (count * 7)))
					{
                        
                        sheet.Cells[(23 - (count * 7)) + i, 1].Value = dataSR.Tables[0].Rows[i][1];
                        
						sheet.Cells[(23-(count*7))+i,2].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 9)) && (i >= (count * 8)))
					{
					
						sheet.Cells[(23-(count*8))+i,3].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 10)) && (i >= (count * 9)))
					{
					
						sheet.Cells[(23-(count*9))+i,5].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 11)) && (i >= (count * 10)))
					{
					
						sheet.Cells[(23-(count*10))+i,8].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 12)) && (i >= (count * 11)))
					{
					
						sheet.Cells[(23-(count*11))+i,10].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 13)) && (i >= (count * 12)))
					{
					
						sheet.Cells[(23-(count*12))+i,11].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 14)) && (i >= (count * 13)))
					{
					
						sheet.Cells[(23-(count*13))+i,12].Value = dataSR.Tables[0].Rows[i][3];
					}
						//third section
					else if (i < (count * 15))
					{
						sheet.Cells[(37-(count*14))+i,1].Value = dataSR.Tables[0].Rows[i][1];
						sheet.Cells[(37-(count*14))+i,2].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if (i < (count * 16))
					{
					
						sheet.Cells[(37-(count*15))+i,3].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if (i < (count * 17))
					{
					
						sheet.Cells[(37-(count*16))+i,5].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if (i < (count * 18))
					{
					
						sheet.Cells[(37-(count*17))+i,8].Value = dataSR.Tables[0].Rows[i][3];
					}
				}
			}
			//To create the 2nd worksheet for FSP 2nd col Direct Access:
			DataSet dataSR1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfsp(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId, 
				"(32004,32010,32016,32022,32028,32034,32040,32046,32052,32058,32064,32070,32076,32082,32088,32094,32100,32106)"));
            
			DataSet dataSR1check = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32004,32010,32016,32022,32028,32034,32040,32046,32052,32058,32064,32070,32076,32082,32088,32094,32100,32106)"));
			
				
			if (dataSR1check.Tables[0].Rows[0][0] != DBNull.Value)
			{	
				/*worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet1 = createOneSheet();*/
				
				worksheetCount++;
				sheet1 = createOneSheet();
				
				if (sqlLocation.IndexOf("Agency") >= 0) 
				{
					sheet1.Name= WorksheetName + "(" + AgencyId + "-" + "Dir Access" + ")";
				}
				else 
				{
					sheet1.Name= WorksheetName + "(" + "Dir Access" + ")";	
				}

				// Report Header
				sheet1.Cells[2,1].Value = Region;
				sheet1.Cells[3,1].Value = State;
				sheet1.Cells[4,1].Value = Agency;
				sheet1.Cells[3,8].Value = "Direct Access";
				sheet1.Cells[4,8].Value = FYHeader;
				sheet1.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet1.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				if(dataDR.Tables[0].Rows.Count>0)	
				   sheet1.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
				if(dataIS.Tables[0].Rows.Count>0)
				   sheet1.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
				for(int i=0;i<dataSR1.Tables[0].Rows.Count;i++)
				{
					if (i < (count * 1))
					{
						sheet1.Cells[(9-(count*0))+i,1].Value = dataSR1.Tables[0].Rows[i][1];
						sheet1.Cells[(9-(count*0))+i,2].Value = dataSR1.Tables[0].Rows[i][3];
					
					}
					else if ((i < (count * 2)) && (i >= (count * 1)))
					{
						sheet1.Cells[(9-(count*1))+i,3].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 3)) && (i >= (count * 2)))
					{
						sheet1.Cells[(9-(count*2))+i,5].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 4)) && (i >= (count * 3)))
					{
						sheet1.Cells[(9-(count*3))+i,8].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 5)) && (i >= (count * 4)))
					{
						sheet1.Cells[(9-(count*4))+i,10].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 6)) && (i >= (count * 5)))
					{
						sheet1.Cells[(9-(count*5))+i,11].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 7)) && (i >= (count * 6)))
					{
						sheet1.Cells[(9-(count*6))+i,12].Value = dataSR1.Tables[0].Rows[i][3];
					}
			
						//2nd section
					else if ((i < (count * 8)) && (i >= (count * 7)))
					{
						sheet1.Cells[(23-(count*7))+i,1].Value = dataSR1.Tables[0].Rows[i][1];
						sheet1.Cells[(23-(count*7))+i,2].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 9)) && (i >= (count * 8)))
					{
					
						sheet1.Cells[(23-(count*8))+i,3].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 10)) && (i >= (count * 9)))
					{
					
						sheet1.Cells[(23-(count*9))+i,5].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 11)) && (i >= (count * 10)))
					{
					
						sheet1.Cells[(23-(count*10))+i,8].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 12)) && (i >= (count * 11)))
					{
					
						sheet1.Cells[(23-(count*11))+i,10].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 13)) && (i >= (count * 12)))
					{
					
						sheet1.Cells[(23-(count*12))+i,11].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 14)) && (i >= (count * 13)))
					{
					
						sheet1.Cells[(23-(count*13))+i,12].Value = dataSR1.Tables[0].Rows[i][3];
					}
						//third section
					else if (i < (count * 15))
					{
						sheet1.Cells[(37-(count*14))+i,1].Value = dataSR1.Tables[0].Rows[i][1];
						sheet1.Cells[(37-(count*14))+i,2].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if (i < (count * 16))
					{
					
						sheet1.Cells[(37-(count*15))+i,3].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if (i < (count * 17))
					{
					
						sheet1.Cells[(37-(count*16))+i,5].Value = dataSR1.Tables[0].Rows[i][3];
					}
					else if (i < (count * 18))
					{
					
						sheet1.Cells[(37-(count*17))+i,8].Value = dataSR1.Tables[0].Rows[i][3];
					}
				}
			}
			//To create the 3rd worksheet for FSP 3rd col Direct Mail:
			DataSet dataSR2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfsp(sqlBenefitType,sqlTime,sqlLocation,
				WorksheetName,FYHeader,Region,State,BenefitType,ProgramId,LOC,count,CYMonthEnd,
				ReportingPoint,Agency,AgencyId, 
				"(32005,32011,32017,32023,32029,32035,32041,32047,32053,32059,32065,32071,32077,32083,32089,32095,32101,32107)"));
			DataSet dataSR2check = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32005,32011,32017,32023,32029,32035,32041,32047,32053,32059,32065,32071,32077,32083,32089,32095,32101,32107)"));
			
				
			if (dataSR2check.Tables[0].Rows[0][0] != DBNull.Value)
			{	
				/*worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet2 = createOneSheet();*/
				worksheetCount++;
				sheet2 = createOneSheet();
				if (sqlLocation.IndexOf("Agency") >= 0) 
				{
					sheet2.Name= WorksheetName + "(" + AgencyId + "-" + "Direct Mail" + ")";
				}
				else 
				{
					sheet2.Name= WorksheetName + "(" + "Direct Mail" + ")";	
				}
				//if((WorksheetName.IndexOf("dsState") >= 0) || (WorksheetName.IndexOf("drState") >= 0)) 
				
				// Report Header
				sheet2.Cells[2,1].Value = Region;
				sheet2.Cells[3,1].Value = State;
				sheet2.Cells[4,1].Value = Agency;
				sheet2.Cells[3,8].Value = "Direct Mail";
				sheet2.Cells[4,8].Value = FYHeader;
				sheet2.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet2.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			    if(dataDR.Tables[0].Rows.Count>0)
				   sheet2.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
				if(dataIS.Tables[0].Rows.Count>0)
			     	sheet2.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
				for(int i=0;i<dataSR2.Tables[0].Rows.Count;i++)
				{
					if (i < (count * 1))
					{
						sheet2.Cells[(9-(count*0))+i,1].Value = dataSR2.Tables[0].Rows[i][1];
						sheet2.Cells[(9-(count*0))+i,2].Value = dataSR2.Tables[0].Rows[i][3];
					
					}
					else if ((i < (count * 2)) && (i >= (count * 1)))
					{
						sheet2.Cells[(9-(count*1))+i,3].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 3)) && (i >= (count * 2)))
					{
						sheet2.Cells[(9-(count*2))+i,5].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 4)) && (i >= (count * 3)))
					{
						sheet2.Cells[(9-(count*3))+i,8].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 5)) && (i >= (count * 4)))
					{
						sheet2.Cells[(9-(count*4))+i,10].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 6)) && (i >= (count * 5)))
					{
						sheet2.Cells[(9-(count*5))+i,11].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 7)) && (i >= (count * 6)))
					{
						sheet2.Cells[(9-(count*6))+i,12].Value = dataSR2.Tables[0].Rows[i][3];
					}
			
						//2nd section
					else if ((i < (count * 8)) && (i >= (count * 7)))
					{
						sheet2.Cells[(23-(count*7))+i,1].Value = dataSR2.Tables[0].Rows[i][1];
						sheet2.Cells[(23-(count*7))+i,2].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 9)) && (i >= (count * 8)))
					{
					
						sheet2.Cells[(23-(count*8))+i,3].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 10)) && (i >= (count * 9)))
					{
					
						sheet2.Cells[(23-(count*9))+i,5].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 11)) && (i >= (count * 10)))
					{
					
						sheet2.Cells[(23-(count*10))+i,8].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 12)) && (i >= (count * 11)))
					{
					
						sheet2.Cells[(23-(count*11))+i,10].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 13)) && (i >= (count * 12)))
					{
					
						sheet2.Cells[(23-(count*12))+i,11].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 14)) && (i >= (count * 13)))
					{
					
						sheet2.Cells[(23-(count*13))+i,12].Value = dataSR2.Tables[0].Rows[i][3];
					}
						//third section
					else if (i < (count * 15))
					{
						sheet2.Cells[(37-(count*14))+i,1].Value = dataSR2.Tables[0].Rows[i][1];
						sheet2.Cells[(37-(count*14))+i,2].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if (i < (count * 16))
					{
					
						sheet2.Cells[(37-(count*15))+i,3].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if (i < (count * 17))
					{
					
						sheet2.Cells[(37-(count*16))+i,5].Value = dataSR2.Tables[0].Rows[i][3];
					}
					else if (i < (count * 18))
					{
					
						sheet2.Cells[(37-(count*17))+i,8].Value = dataSR2.Tables[0].Rows[i][3];
					}
				}
			}
			//To create the 4th worksheet for FSP 4th col Over count:
			DataSet dataSR3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfsp(sqlBenefitType,sqlTime,sqlLocation,
				WorksheetName,FYHeader,Region,State,BenefitType,ProgramId,LOC,count,CYMonthEnd,
				ReportingPoint,Agency,AgencyId, 
				"(32006,32012,32018,32024,32030,32036,32042,32048,32054,32060,32066,32072,32078,32084,32090,32096,32102,32108)"));
			DataSet dataSR3check = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32006,32012,32018,32024,32030,32036,32042,32048,32054,32060,32066,32072,32078,32084,32090,32096,32102,32108)"));
			
				
			if (dataSR3check.Tables[0].Rows[0][0] != DBNull.Value)
			{	
				/*worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet3 = createOneSheet();*/
				worksheetCount++;
				sheet3 = createOneSheet();
				
			    if (sqlLocation.IndexOf("Agency") >= 0) 
				{
					sheet3.Name= WorksheetName + "(" + AgencyId + "-" + "Over Counter" + ")";
				}
				else 
				{
					sheet3.Name= WorksheetName + "(" + "Over Counter" + ")";	
				}

				// Report Header
				sheet3.Cells[2,1].Value = Region;
				sheet3.Cells[3,1].Value = State;
				sheet3.Cells[4,1].Value = Agency;
				sheet3.Cells[3,8].Value = "Over Counter";
				sheet3.Cells[4,8].Value = FYHeader;
				sheet3.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet3.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				if(dataDR.Tables[0].Rows.Count>0)
				   sheet3.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
				if(dataIS.Tables[0].Rows.Count>0)
				   sheet3.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
				for(int i=0;i<dataSR3.Tables[0].Rows.Count;i++)
				{
					if (i < (count * 1))
					{
						sheet3.Cells[(9-(count*0))+i,1].Value = dataSR3.Tables[0].Rows[i][1];
						sheet3.Cells[(9-(count*0))+i,2].Value = dataSR3.Tables[0].Rows[i][3];
					
					}
					else if ((i < (count * 2)) && (i >= (count * 1)))
					{
						sheet3.Cells[(9-(count*1))+i,3].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 3)) && (i >= (count * 2)))
					{
						sheet3.Cells[(9-(count*2))+i,5].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 4)) && (i >= (count * 3)))
					{
						sheet3.Cells[(9-(count*3))+i,8].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 5)) && (i >= (count * 4)))
					{
						sheet3.Cells[(9-(count*4))+i,10].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 6)) && (i >= (count * 5)))
					{
						sheet3.Cells[(9-(count*5))+i,11].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 7)) && (i >= (count * 6)))
					{
						sheet3.Cells[(9-(count*6))+i,12].Value = dataSR3.Tables[0].Rows[i][3];
					}
			
						//2nd section
					else if ((i < (count * 8)) && (i >= (count * 7)))
					{
						sheet3.Cells[(23-(count*7))+i,1].Value = dataSR3.Tables[0].Rows[i][1];
						sheet3.Cells[(23-(count*7))+i,2].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 9)) && (i >= (count * 8)))
					{
					
						sheet3.Cells[(23-(count*8))+i,3].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 10)) && (i >= (count * 9)))
					{
					
						sheet3.Cells[(23-(count*9))+i,5].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 11)) && (i >= (count * 10)))
					{
					
						sheet3.Cells[(23-(count*10))+i,8].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 12)) && (i >= (count * 11)))
					{
					
						sheet3.Cells[(23-(count*11))+i,10].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 13)) && (i >= (count * 12)))
					{
					
						sheet3.Cells[(23-(count*12))+i,11].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 14)) && (i >= (count * 13)))
					{
					
						sheet3.Cells[(23-(count*13))+i,12].Value = dataSR3.Tables[0].Rows[i][3];
					}
						//third section
					else if (i < (count * 15))
					{
						sheet3.Cells[(37-(count*14))+i,1].Value = dataSR3.Tables[0].Rows[i][1];
						sheet3.Cells[(37-(count*14))+i,2].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if (i < (count * 16))
					{
					
						sheet3.Cells[(37-(count*15))+i,3].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if (i < (count * 17))
					{
					
						sheet3.Cells[(37-(count*16))+i,5].Value = dataSR3.Tables[0].Rows[i][3];
					}
					else if (i < (count * 18))
					{
					
						sheet3.Cells[(37-(count*17))+i,8].Value = dataSR3.Tables[0].Rows[i][3];
					}
				}
			}
			//To create the 5th worksheet for FSP 5th col Direct Del:
			DataSet dataSR4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfsp(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId, 
				"(32007,32013,32019,32025,32031,32037,32043,32049,32055,32061,32067,32073,32079,32085,32091,32097,32103,32109)"));
			DataSet dataSR4check = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32007,32013,32019,32025,32031,32037,32043,32049,32055,32061,32067,32073,32079,32085,32091,32097,32103,32109)"));
			
				
			if (dataSR4check.Tables[0].Rows[0][0] != DBNull.Value)
			{	
				
				worksheetCount++;
				sheet4 = createOneSheet();
				
				if (sqlLocation.IndexOf("Agency") >= 0) 
				{
					sheet4.Name= WorksheetName + "(" + AgencyId + "-" + "Direct Del" + ")";
				}
				else 
				{
					sheet4.Name= WorksheetName + "(" + "Direct Del" + ")";	
				}
				// Report Header
				sheet4.Cells[2,1].Value = Region;
				sheet4.Cells[3,1].Value = State;
				sheet4.Cells[4,1].Value = Agency;
				sheet4.Cells[3,8].Value = "Direct Delivery";
				sheet4.Cells[4,8].Value = FYHeader;
				sheet4.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet4.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				if(dataDR.Tables[0].Rows.Count>0)	
				   sheet4.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
				if(dataIS.Tables[0].Rows.Count>0)
				   sheet4.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
				for(int i=0;i<dataSR4.Tables[0].Rows.Count;i++)
				{
					if (i < (count * 1))
					{
						sheet4.Cells[(9-(count*0))+i,1].Value = dataSR4.Tables[0].Rows[i][1];
						sheet4.Cells[(9-(count*0))+i,2].Value = dataSR4.Tables[0].Rows[i][3];
					
					}
					else if ((i < (count * 2)) && (i >= (count * 1)))
					{
						sheet4.Cells[(9-(count*1))+i,3].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 3)) && (i >= (count * 2)))
					{
						sheet4.Cells[(9-(count*2))+i,5].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 4)) && (i >= (count * 3)))
					{
						sheet4.Cells[(9-(count*3))+i,8].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 5)) && (i >= (count * 4)))
					{
						sheet4.Cells[(9-(count*4))+i,10].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 6)) && (i >= (count * 5)))
					{
						sheet4.Cells[(9-(count*5))+i,11].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 7)) && (i >= (count * 6)))
					{
						sheet4.Cells[(9-(count*6))+i,12].Value = dataSR4.Tables[0].Rows[i][3];
					}
			
						//2nd section
					else if ((i < (count * 8)) && (i >= (count * 7)))
					{
						sheet4.Cells[(23-(count*7))+i,1].Value = dataSR4.Tables[0].Rows[i][1];
						sheet4.Cells[(23-(count*7))+i,2].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 9)) && (i >= (count * 8)))
					{
					
						sheet4.Cells[(23-(count*8))+i,3].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 10)) && (i >= (count * 9)))
					{
					
						sheet4.Cells[(23-(count*9))+i,5].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 11)) && (i >= (count * 10)))
					{
					
						sheet4.Cells[(23-(count*10))+i,8].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 12)) && (i >= (count * 11)))
					{
					
						sheet4.Cells[(23-(count*11))+i,10].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 13)) && (i >= (count * 12)))
					{
					
						sheet4.Cells[(23-(count*12))+i,11].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 14)) && (i >= (count * 13)))
					{
					
						sheet4.Cells[(23-(count*13))+i,12].Value = dataSR4.Tables[0].Rows[i][3];
					}
						//third section
					else if (i < (count * 15))
					{
						sheet4.Cells[(37-(count*14))+i,1].Value = dataSR4.Tables[0].Rows[i][1];
						sheet4.Cells[(37-(count*14))+i,2].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if (i < (count * 16))
					{
					
						sheet4.Cells[(37-(count*15))+i,3].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if (i < (count * 17))
					{
					
						sheet4.Cells[(37-(count*16))+i,5].Value = dataSR4.Tables[0].Rows[i][3];
					}
					else if (i < (count * 18))
					{
					
						sheet4.Cells[(37-(count*17))+i,8].Value = dataSR4.Tables[0].Rows[i][3];
					}
				}
			}
	
			//This handles the Coupon Totals of all the 5 columns:
			string sqltotal = "SELECT CYM.CYMonth, DateName(month,CYM.Month), ISNULL(M.CellValue, '0') " + 
				"FROM (SELECT CYMONTH,DESCRIPTION AS MONTH FROM TCYMONTH WHERE " + 
				sqlTime + ") CYM LEFT JOIN " + 
				"(SELECT CYMONTH,SUM(CELLVALUE) AS CELLVALUE FROM $DB$.dbo.TMEASURE032 WHERE " + sqlTime + 
				"AND ELEMENTID in ($ElementId$)";
			if (sqlLocation != "")
				sqltotal += " and IsSystemEstimate <> 1 and " + sqlLocation;
			sqltotal += " GROUP BY CYMONTH ) M ON CYM.CYMONTH = M.CYMONTH ORDER BY CYM.CYMONTH";
			sqltotal = sqltotal.Replace("$DB$",SqlAccess.SqlDB_Analysis);
			
			string sqltotal1 = sqltotal.Replace("$ElementId$", "32003,32004,32005,32006,32007");
			string sqltotal2 = sqltotal.Replace("$ElementId$", "32009,32010,32011,32012,32013");
			string sqltotal3 = sqltotal.Replace("$ElementId$", "32015,32016,32017,32018,32019");
			string sqltotal4 = sqltotal.Replace("$ElementId$", "32021,32022,32023,32024,32025");
			string sqltotal5 = sqltotal.Replace("$ElementId$", "32027,32028,32029,32030,32031");
			string sqltotal6 = sqltotal.Replace("$ElementId$", "32033,32034,32035,32036,32037");
			string sqltotal7 = sqltotal.Replace("$ElementId$", "32039,32040,32041,32042,32043");
			string sqltotal8 = sqltotal.Replace("$ElementId$", "32045,32046,32047,32048,32049");
			string sqltotal9 = sqltotal.Replace("$ElementId$", "32051,32052,32053,32054,32055");
			string sqltotal10 = sqltotal.Replace("$ElementId$", "32057,32058,32059,32060,32061");
			string sqltotal11 = sqltotal.Replace("$ElementId$", "32063,32064,32065,32066,32067");
			string sqltotal12 = sqltotal.Replace("$ElementId$", "32069,32070,32071,32072,32073");
			string sqltotal13 = sqltotal.Replace("$ElementId$", "32075,32076,32077,32078,32079");
			string sqltotal14 = sqltotal.Replace("$ElementId$", "32081,32082,32083,32084,32085");
			string sqltotal15 = sqltotal.Replace("$ElementId$", "32087,32088,32089,32090,32091");
			string sqltotal16 = sqltotal.Replace("$ElementId$", "32093,32094,32095,32096,32097");
			string sqltotal17 = sqltotal.Replace("$ElementId$", "32099,32100,32101,32102,32103");
			string sqltotal18 = sqltotal.Replace("$ElementId$", "32105,32106,32107,32108,32109");
               
			//COUPON TOTALS				
			//All section DataSet:
			datatotal1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal1);
			datatotal2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal2);
			datatotal3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal3);
			datatotal4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal4);
			datatotal5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal5);
			datatotal6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal6);
			datatotal7 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal7);
			datatotal8 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal8);
			datatotal9 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal9);
			datatotal10 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal10);
			datatotal11 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal11);
			datatotal12 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal12);
			datatotal13 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal13);
			datatotal14 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal14);
			datatotal15 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal15);
			datatotal16 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal16);
			datatotal17 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal17);
			datatotal18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal18);
		    //removed the elementids 32001 and 32002 to avoid the coupon tot worksheet showng up in case of not any coupon RP workheet.
			string sqltotalcheck = "SELECT sum(M.CellValue)  FROM " + 
				"(SELECT CYMONTH,DESCRIPTION AS MONTH FROM TCYMONTH WHERE " + 
				sqlTime + " ) CYM LEFT JOIN " + 
				"(SELECT CYMONTH,SUM(CELLVALUE) AS CELLVALUE FROM $DB$.dbo.TMEASURE032 WHERE " + sqlTime +  
				"AND ELEMENTID in (32003,32004,32005,32006,32007, " + 
				"32009,32010,32011,32012,32013,32015,32016,32017,32018,32019,32021,32022,32023,32024,32025, " + 
				"32027,32028,32029,32030,32031,32033,32034,32035,32036,32037,32039,32040,32041,32042,32043, " + 
				"32045,32046,32047,32048,32049,32051,32052,32053,32054,32055,32057,32058,32059,32060,32061, " + 
				"32063,32064,32065,32066,32067,32069,32070,32071,32072,32073,32075,32076,32077,32078,32079, " + 
				"32081,32082,32083,32084,32085,32087,32088,32089,32090,32091,32093,32094,32095,32096,32097, " + 
				"32099,32100,32101,32102,32103,32105,32106,32107,32108,32109) ";
			if (sqlLocation != "")
				sqltotalcheck += " and IsSystemEstimate <> 1 and " + sqlLocation;
				
			sqltotalcheck += " GROUP BY CYMONTH ) M ON CYM.CYMONTH = M.CYMONTH ";
			sqltotalcheck = sqltotalcheck.Replace("$DB$",SqlAccess.SqlDB_Analysis);

			DataSet datatotalcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotalcheck);
            //All these if statements are not to show the coupon total worksheet in case we have only one statetotal coupon worksheet (DE Total(Direct mail).
			if ((dataSRcheck.Tables[0].Rows[0][0] != DBNull.Value) && (dataSR1check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR2check.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR3check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR4check.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR1check.Tables[0].Rows[0][0] != DBNull.Value) && 
				(dataSR2check.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR3check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR4check.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR1check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR2check.Tables[0].Rows[0][0] != DBNull.Value) && (dataSR3check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR4check.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR1check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR2check.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR3check.Tables[0].Rows[0][0] != DBNull.Value) && 
				(dataSR4check.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR1check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR2check.Tables[0].Rows[0][0] == DBNull.Value) && (dataSR3check.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSR4check.Tables[0].Rows[0][0] != DBNull.Value))
			{;}
			else 
			if ((datatotalcheck.Tables[0].Rows[0][0] != DBNull.Value) && (sqlLocation.IndexOf("Agency") < 0)) 
			{

				/*worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet5 = createOneSheet();*/
				worksheetCount++;
				sheet5 = createOneSheet();
				sheet5.Name= WorksheetName + "(" + "Coupon Total" + ")";

				// Report Header
				sheet5.Cells[2,1].Value = Region;
				sheet5.Cells[3,1].Value = State;
				sheet5.Cells[4,1].Value = Agency;
				sheet5.Cells[3,8].Value = BENEFIT_TYPE_COUPON_TOTALS;
				sheet5.Cells[4,8].Value = FYHeader;
				sheet5.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet5.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
                if(dataDR.Tables[0].Rows.Count>0)
				   sheet5.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
				if(dataIS.Tables[0].Rows.Count>0)
				   sheet5.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];

				for (int i=0; i<datatotal1.Tables[0].Rows.Count; i++)
				{
					sheet5.Cells[9+i,1].Value = datatotal1.Tables[0].Rows[i][1];
					sheet5.Cells[9+i,2].Value = datatotal1.Tables[0].Rows[i][2];
					sheet5.Cells[9+i,3].Value = datatotal2.Tables[0].Rows[i][2];
					sheet5.Cells[9+i,5].Value = datatotal3.Tables[0].Rows[i][2];
					sheet5.Cells[9+i,8].Value = datatotal4.Tables[0].Rows[i][2];
					sheet5.Cells[9+i,10].Value = datatotal5.Tables[0].Rows[i][2];
					sheet5.Cells[9+i,11].Value = datatotal6.Tables[0].Rows[i][2];
					sheet5.Cells[9+i,12].Value = datatotal7.Tables[0].Rows[i][2];
					sheet5.Cells[23+i,1].Value = datatotal8.Tables[0].Rows[i][1];
					sheet5.Cells[23+i,2].Value = datatotal8.Tables[0].Rows[i][2];
					sheet5.Cells[23+i,3].Value = datatotal9.Tables[0].Rows[i][2];
					sheet5.Cells[23+i,5].Value = datatotal10.Tables[0].Rows[i][2];
					sheet5.Cells[23+i,8].Value = datatotal11.Tables[0].Rows[i][2];
					sheet5.Cells[23+i,10].Value = datatotal12.Tables[0].Rows[i][2];
					sheet5.Cells[23+i,11].Value = datatotal13.Tables[0].Rows[i][2];
					sheet5.Cells[23+i,12].Value = datatotal14.Tables[0].Rows[i][2];
					sheet5.Cells[37+i,1].Value = datatotal15.Tables[0].Rows[i][1];
					sheet5.Cells[37+i,2].Value = datatotal15.Tables[0].Rows[i][2];
					sheet5.Cells[37+i,3].Value = datatotal16.Tables[0].Rows[i][2];
					sheet5.Cells[37+i,5].Value = datatotal17.Tables[0].Rows[i][2];
					sheet5.Cells[37+i,8].Value = datatotal18.Tables[0].Rows[i][2];
				}
			}			
		}
		private void BindDataNonCoupTotal(string sqlBenefitType, string sqlTime, string sqlLocation, 
			string WorksheetName, string FYHeader, string Region, 
			string State, string BenefitType, string ProgramId, string LOC,int count,string CYMonthEnd,
			string ReportingPoint,string Agency,string AgencyId)
		{
			//Get datasets for each non-coupon programId:
			DataSet dataSRcheck1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlnonfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				"'FSP.EBTO1.EB'",LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			DataSet dataSRcheck2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlnonfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				"'FSP.PCOD1.CA'",LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			DataSet dataSRcheck3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlnonfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				"'FSP.FPKO1.FP'",LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			DataSet dataSRcheck4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlnonfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				"'FSP.SSIO1.CA'",LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			DataSet dataSRcheck5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlnonfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				"'FSP.WRID1.CA'",LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			DataSet dataSRcheck6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlnonfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				"'FSP.WRID2.CA'",LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			
			// Non coupon Total statements:
			//DataSet dataDR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,Getsql(sqlBenefitType,sqlLocation,CYMonthEnd));
					
			//This handles the NonCoupon Totals of all the 5 columns:
		
			string sqltotal = "SELECT CYM.CYMonth, DateName(month,CYM.Month), ISNULL(M.CellValue, '0') " + 
				"FROM (SELECT CYMONTH,DESCRIPTION AS MONTH FROM TCYMONTH WHERE " + 
				sqlTime + ") CYM LEFT JOIN " + 
				"(SELECT CYMONTH,SUM(CELLVALUE) AS CELLVALUE FROM $DB$.dbo.TMEASURE032 WHERE " + sqlTime + 
				"AND ELEMENTID in ($ElementId$) AND " + sqlBenefitType;
			if (sqlLocation != "")
				sqltotal += " and IsSystemestimate <> 1 and " + sqlLocation;
			sqltotal += " GROUP BY CYMONTH ) M ON CYM.CYMONTH = M.CYMONTH ORDER BY CYM.CYMONTH";
			sqltotal = sqltotal.Replace("$DB$",SqlAccess.SqlDB_Analysis);
			
			string sqltotal1 = sqltotal.Replace("$ElementId$", "32008");
			string sqltotal2 = sqltotal.Replace("$ElementId$", "32014");
			string sqltotal3 = sqltotal.Replace("$ElementId$", "32020");
			string sqltotal4 = sqltotal.Replace("$ElementId$", "32026");
			string sqltotal5 = sqltotal.Replace("$ElementId$", "32032");
			string sqltotal6 = sqltotal.Replace("$ElementId$", "32038");
			string sqltotal7 = sqltotal.Replace("$ElementId$", "32044");
			string sqltotal8 = sqltotal.Replace("$ElementId$", "32050");
			string sqltotal9 = sqltotal.Replace("$ElementId$", "32056");
			string sqltotal10 = sqltotal.Replace("$ElementId$", "32062");
			string sqltotal11 = sqltotal.Replace("$ElementId$", "32068");
			string sqltotal12 = sqltotal.Replace("$ElementId$", "32074");
			string sqltotal13 = sqltotal.Replace("$ElementId$", "32080");
			string sqltotal14 = sqltotal.Replace("$ElementId$", "32086");
			string sqltotal15 = sqltotal.Replace("$ElementId$", "32092");
			string sqltotal16 = sqltotal.Replace("$ElementId$", "32098");
			string sqltotal17 = sqltotal.Replace("$ElementId$", "32104");
			string sqltotal18 = sqltotal.Replace("$ElementId$", "32110");
               
			//nonCOUPON TOTALS				
			//All section DataSet:
			datatotalnoncoup1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal1);
			datatotalnoncoup2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal2);
			datatotalnoncoup3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal3);
			datatotalnoncoup4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal4);
			datatotalnoncoup5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal5);
			datatotalnoncoup6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal6);
			datatotalnoncoup7 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal7);
			datatotalnoncoup8 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal8);
			datatotalnoncoup9 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal9);
			datatotalnoncoup10 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal10);
			datatotalnoncoup11 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal11);
			datatotalnoncoup12 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal12);
			datatotalnoncoup13 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal13);
			datatotalnoncoup14 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal14);
			datatotalnoncoup15 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal15);
			datatotalnoncoup16 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal16);
			datatotalnoncoup17 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal17);
			datatotalnoncoup18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqltotal18);

			string sqlnontotalcheck = "SELECT sum(M.CellValue)  FROM " + 
				"(SELECT CYMONTH,DESCRIPTION AS MONTH FROM TCYMONTH WHERE " + 
				sqlTime + " ) CYM LEFT JOIN " + 
				"(SELECT CYMONTH,SUM(CELLVALUE) AS CELLVALUE FROM $DB$.dbo.TMEASURE032 WHERE " + sqlTime +  
				"AND ELEMENTID in (32008,32014,32020,32026,32032,32038,32044, " + 
				"32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110) and " + sqlBenefitType;
			if (sqlLocation != "")
				sqlnontotalcheck += " and IsSystemestimate <> 1 and " + sqlLocation;
			sqlnontotalcheck += " GROUP BY CYMONTH ) M ON CYM.CYMONTH = M.CYMONTH";
			sqlnontotalcheck = sqlnontotalcheck.Replace("$DB$",SqlAccess.SqlDB_Analysis);
			
			DataSet datanontotalcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlnontotalcheck);
			//
			//All these if statements are not to show the NONcoupon total worksheet in case we have only one statetotal NONcoupon worksheet (DE Total(FSP.EBT01.EB).
			if ((dataSRcheck1.Tables[0].Rows[0][0] != DBNull.Value) && (dataSRcheck2.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck3.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck4.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck5.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck1.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck2.Tables[0].Rows[0][0] != DBNull.Value) && 
				(dataSRcheck3.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck4.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck5.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck1.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck2.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck3.Tables[0].Rows[0][0] != DBNull.Value) && (dataSRcheck4.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck5.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck1.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck2.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck3.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck4.Tables[0].Rows[0][0] != DBNull.Value) && 
				(dataSRcheck5.Tables[0].Rows[0][0] == DBNull.Value))
			{;}
			else if ((dataSRcheck1.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck2.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck3.Tables[0].Rows[0][0] == DBNull.Value) && (dataSRcheck4.Tables[0].Rows[0][0] == DBNull.Value) && 
				(dataSRcheck5.Tables[0].Rows[0][0] != DBNull.Value))
			{;}
			//
            //If only one non-coupon program participates, then dont have to show the non-coupon total worksheet.
			else if (dsNonCoupon.Tables[0].Rows.Count < 2)
			{
					;
			}
			else 
			{
				if ((datanontotalcheck.Tables[0].Rows[0][0] != DBNull.Value) && (sqlLocation.IndexOf("Agency") < 0)) 
				{
				
					worksheetCount++;
					sheet6 = createOneSheet();
					sheet6.Name= WorksheetName + "(" + "Non-Coup Total" + ")";
			
					bool isLocationUS = (WorksheetName == "US");
						
					// Report Header
					sheet6.Cells[2,1].Value = Region;
					sheet6.Cells[3,1].Value = State;
					sheet6.Cells[4,1].Value = Agency;
					sheet6.Cells[3,8].Value = BenefitType;
					sheet6.Cells[4,8].Value = FYHeader;
					sheet6.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet6.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
					if(dataDR.Tables[0].Rows.Count>0)
					   sheet6.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
                    if (dataIS.Tables[0].Rows.Count>0)
					    sheet6.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
					for (int i=0; i<datatotalnoncoup1.Tables[0].Rows.Count; i++)
					{
						sheet6.Cells[9+i,1].Value = datatotalnoncoup1.Tables[0].Rows[i][1];
						sheet6.Cells[9+i,2].Value = datatotalnoncoup1.Tables[0].Rows[i][2];
						sheet6.Cells[9+i,3].Value = datatotalnoncoup2.Tables[0].Rows[i][2];
						sheet6.Cells[9+i,5].Value = datatotalnoncoup3.Tables[0].Rows[i][2];
						sheet6.Cells[9+i,8].Value = datatotalnoncoup4.Tables[0].Rows[i][2];
						sheet6.Cells[9+i,10].Value = datatotalnoncoup5.Tables[0].Rows[i][2];
						sheet6.Cells[9+i,11].Value = datatotalnoncoup6.Tables[0].Rows[i][2];
						sheet6.Cells[9+i,12].Value = datatotalnoncoup7.Tables[0].Rows[i][2];
						sheet6.Cells[23+i,1].Value = datatotalnoncoup8.Tables[0].Rows[i][1];
						sheet6.Cells[23+i,2].Value = datatotalnoncoup8.Tables[0].Rows[i][2];
						sheet6.Cells[23+i,3].Value = datatotalnoncoup9.Tables[0].Rows[i][2];
						sheet6.Cells[23+i,5].Value = datatotalnoncoup10.Tables[0].Rows[i][2];
						sheet6.Cells[23+i,8].Value = datatotalnoncoup11.Tables[0].Rows[i][2];
						sheet6.Cells[23+i,10].Value = datatotalnoncoup12.Tables[0].Rows[i][2];
						sheet6.Cells[23+i,11].Value = datatotalnoncoup13.Tables[0].Rows[i][2];
						sheet6.Cells[23+i,12].Value = datatotalnoncoup14.Tables[0].Rows[i][2];
						sheet6.Cells[37+i,1].Value = datatotalnoncoup15.Tables[0].Rows[i][1];
						sheet6.Cells[37+i,2].Value = datatotalnoncoup15.Tables[0].Rows[i][2];
						sheet6.Cells[37+i,3].Value = datatotalnoncoup16.Tables[0].Rows[i][2];
						sheet6.Cells[37+i,5].Value = datatotalnoncoup17.Tables[0].Rows[i][2];
						sheet6.Cells[37+i,8].Value = datatotalnoncoup18.Tables[0].Rows[i][2];
					}
				}
			}
		}
		
		private void BindDataCoupandNoncoup(string WorksheetName, string FYHeader, string Region, 
			string State, string BenefitType, string ProgramId, string LOC,int count,string CYMonthEnd,
			string ReportingPoint,string Agency,string AgencyId)
		{
			//Coup and Non-coup
			if (sqlLocation.IndexOf("Agency") < 0)
			{
				/*worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet7 = createOneSheet();*/
				worksheetCount++;
				sheet7 = createOneSheet();
				sheet7.Name= WorksheetName + "(" + "Coup&Non-Coup Total" + ")";
			
								
				// Report Header
				sheet7.Cells[2,1].Value = Region;
				sheet7.Cells[3,1].Value = State;
				sheet7.Cells[4,1].Value = Agency;
				sheet7.Cells[3,8].Value = BenefitType;
				sheet7.Cells[4,8].Value = FYHeader;
				sheet7.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet7.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			    if (dataDR.Tables[0].Rows.Count>0)
				    sheet7.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
				if (dataIS.Tables[0].Rows.Count>0) 
				   sheet7.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
				for(int i=0;i<datatotalnoncoup1.Tables[0].Rows.Count;i++)
				{
				
					sheet7.Cells[9+i,1].Value = datatotalnoncoup1.Tables[0].Rows[i][1];
					sheet7.Cells[9+i,2].Value = Convert.ToDouble(datatotal1.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup1.Tables[0].Rows[i][2]);
					sheet7.Cells[9+i,3].Value = Convert.ToDouble(datatotal2.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup2.Tables[0].Rows[i][2]);
					sheet7.Cells[9+i,5].Value = Convert.ToDouble(datatotal3.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup3.Tables[0].Rows[i][2]);
					sheet7.Cells[9+i,8].Value = Convert.ToDouble(datatotal4.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup4.Tables[0].Rows[i][2]);
					sheet7.Cells[9+i,10].Value = Convert.ToDouble(datatotal5.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup5.Tables[0].Rows[i][2]);
					sheet7.Cells[9+i,11].Value = Convert.ToDouble(datatotal6.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup6.Tables[0].Rows[i][2]);
					sheet7.Cells[9+i,12].Value = Convert.ToDouble(datatotal7.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup7.Tables[0].Rows[i][2]);
					sheet7.Cells[23+i,1].Value =datatotalnoncoup8.Tables[0].Rows[i][1];
					sheet7.Cells[23+i,2].Value = Convert.ToDouble(datatotal8.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup8.Tables[0].Rows[i][2]);
					sheet7.Cells[23+i,3].Value = Convert.ToDouble(datatotal9.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup9.Tables[0].Rows[i][2]);
					sheet7.Cells[23+i,5].Value = Convert.ToDouble(datatotal10.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup10.Tables[0].Rows[i][2]);
					sheet7.Cells[23+i,8].Value = Convert.ToDouble(datatotal11.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup11.Tables[0].Rows[i][2]);
					sheet7.Cells[23+i,10].Value = Convert.ToDouble(datatotal12.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup12.Tables[0].Rows[i][2]);
					sheet7.Cells[23+i,11].Value = Convert.ToDouble(datatotal13.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup13.Tables[0].Rows[i][2]);
					sheet7.Cells[23+i,12].Value = Convert.ToDouble(datatotal14.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup14.Tables[0].Rows[i][2]);
					sheet7.Cells[37+i,1].Value = datatotalnoncoup15.Tables[0].Rows[i][1];
					sheet7.Cells[37+i,2].Value = Convert.ToDouble(datatotal15.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup15.Tables[0].Rows[i][2]);
					sheet7.Cells[37+i,3].Value = Convert.ToDouble(datatotal16.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup16.Tables[0].Rows[i][2]);
					sheet7.Cells[37+i,5].Value = Convert.ToDouble(datatotal17.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup17.Tables[0].Rows[i][2]);
					sheet7.Cells[37+i,8].Value = Convert.ToDouble(datatotal18.Tables[0].Rows[i][2]) + Convert.ToDouble(datatotalnoncoup18.Tables[0].Rows[i][2]);
				
				}	
			}
		}
		//This method for 'Other' col of form 46:
		private void BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
			string WorksheetName, string FYHeader, string Region, 
			string State, string BenefitType, string ProgramId, string LOC,int count,string CYMonthEnd,
			string ReportingPoint,string Agency,string AgencyId)
		{
			// Form 46 elements
			dataDR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, Getsql(sqlLocation,sqlTime,"32001"));
			dataIS = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsql(sqlLocation,sqlTime,"32002"));		
			DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfsp(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,
				BenefitType,ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			DataSet dataSRcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlfspcheck(sqlBenefitType,sqlTime,sqlLocation,WorksheetName,FYHeader,Region,State,BenefitType,
				ProgramId,LOC,count,CYMonthEnd,ReportingPoint,Agency,AgencyId,
				"(32008,32014,32020,32026,32032,32038,32044,32050,32056,32062,32068,32074,32080,32086,32092,32098,32104,32110)"));
			
				
			if (dataSRcheck.Tables[0].Rows[0][0] != DBNull.Value)
			{	
				/*worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet = createOneSheet();*/
				worksheetCount++;
				sheet = createOneSheet();
							
				if (sqlLocation.IndexOf("Agency") >= 0) 
				{
//					sheet.Name= WorksheetName + "(" + AgencyId + "-" + ProgramId + ")";
					sheet.Name= WorksheetName + "(" + AgencyId + "-" + ConvertDisplay.SwitchDisplay(ProgramId.ToString(), 0, "ProgramId") + ")";
				}
				else 
				{
//					sheet.Name= WorksheetName + "(" + ProgramId + ")";	
					sheet.Name= WorksheetName + "(" + ConvertDisplay.SwitchDisplay(ProgramId.ToString(), 0, "ProgramId") + ")";	
				}

				bool isLocationUS = (WorksheetName == "US");
						
				// Report Header
				sheet.Cells[2,1].Value = Region;
				sheet.Cells[3,1].Value = State;
				sheet.Cells[4,1].Value = Agency;
				sheet.Cells[3,8].Value = BenefitType;
				sheet.Cells[4,8].Value = FYHeader;
				sheet.Cells[5, 1].Value = "Program: " + ConvertDisplay.SwitchDisplay(ProgramId.ToString(), 0, "ProgramId");
				sheet.Cells[1,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,13].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			if (dataDR.Tables[0].Rows.Count > 0)
				sheet.Cells[6,8].Value = dataDR.Tables[0].Rows[0][1];
			if (dataIS.Tables[0].Rows.Count > 0)
				sheet.Cells[6,12].Value = dataIS.Tables[0].Rows[0][1];
				for(int i=0;i<dataSR.Tables[0].Rows.Count;i++)
				{
					if (i < (count * 1))
					{
						sheet.Cells[(9-(count*0))+i,1].Value = dataSR.Tables[0].Rows[i][1];
						sheet.Cells[(9-(count*0))+i,2].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 2)) && (i >= (count * 1)))
					{
						sheet.Cells[(9-(count*1))+i,3].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 3)) && (i >= (count * 2)))
					{
						sheet.Cells[(9-(count*2))+i,5].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 4)) && (i >= (count * 3)))
					{
                        if (FiscalYear < splitYear )
                        {
                            sheet.Cells[(9 - (count * 3)) + i, 8].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
					else if ((i < (count * 5)) && (i >= (count * 4)))
					{
						sheet.Cells[(9-(count*4))+i,10].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 6)) && (i >= (count * 5)))
					{
						sheet.Cells[(9-(count*5))+i,11].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if ((i < (count * 7)) && (i >= (count * 6)))
					{
						sheet.Cells[(9-(count*6))+i,12].Value = dataSR.Tables[0].Rows[i][3];
					}
			
						//2nd section
					else if ((i < (count * 8)) && (i >= (count * 7)))
					{
                        if (FiscalYear < splitYear)
                        {
						 sheet.Cells[(23-(count*7))+i,1].Value = dataSR.Tables[0].Rows[i][1];
                         sheet.Cells[(23 - (count * 7)) + i, 2].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
					else if ((i < (count * 9)) && (i >= (count * 8)))
					{
                        if (FiscalYear < splitYear)
                        {
                            sheet.Cells[(23 - (count * 8)) + i, 3].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
					else if ((i < (count * 10)) && (i >= (count * 9)))
					{
                        if (FiscalYear < splitYear)
                        {
                            sheet.Cells[(23 - (count * 9)) + i, 5].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
					else if ((i < (count * 11)) && (i >= (count * 10)))
					{
                        if (FiscalYear < splitYear)
                        {
                            sheet.Cells[(23 - (count * 10)) + i, 8].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
					else if ((i < (count * 12)) && (i >= (count * 11)))
					{
                        if (FiscalYear < splitYear)
                        {
                            sheet.Cells[(23 - (count * 11)) + i, 10].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
					else if ((i < (count * 13)) && (i >= (count * 12)))
					{
                        if (FiscalYear < splitYear)
                        {
                            sheet.Cells[(23 - (count * 12)) + i, 11].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
					else if ((i < (count * 14)) && (i >= (count * 13)))
					{
                        if (FiscalYear < splitYear)
                        {
                            sheet.Cells[(23 - (count * 13)) + i, 12].Value = dataSR.Tables[0].Rows[i][3];
                        }
					}
						//third section
					else if (i < (count * 15))
					{
						sheet.Cells[(37-(count*14))+i,1].Value = dataSR.Tables[0].Rows[i][1];
						sheet.Cells[(37-(count*14))+i,2].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if (i < (count * 16))
					{
					
						sheet.Cells[(37-(count*15))+i,3].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if (i < (count * 17))
					{
					
						sheet.Cells[(37-(count*16))+i,5].Value = dataSR.Tables[0].Rows[i][3];
					}
					else if (i < (count * 18))
					{
					
						sheet.Cells[(37-(count*17))+i,8].Value = dataSR.Tables[0].Rows[i][3];
					}
				}
			}
		}

			
		//BindFootnotes(sheet, ProgramId, BenefitType);
		
		/*private void BindFootnotes(SAWorksheet sheet, string ProgramId, string BenefitType)
		{
			int rowIndex = 41;

			if (ProgramId != "")
			{
				switch (ProgramId)
				{
					case "FSP.FSPO1.FS":
						//sheet.Cells[rowIndex++, 1].Value = "1  Reflects state coupon data only, excluding demonstration projects (EBT, PCO, SSI WRI Coupon or Cash).";
						break;
					case "FSP.EBTO1.EB":
					case "FSP.PCOD1.CA":
					case "FSP.SSIO1.CA":
					case "FSP.WRID1.CA":
					case "FSP.WRID2.CA":
						sheet.Cells[rowIndex++,1].Value = "1  Reflects specific noncoupon project data only -- as indicated on line 5.";
						break;
				}
			}
			else
			{
				switch (BenefitType)
				{
					case BENEFIT_TYPE_NONCOUPON_TOTALS:
						sheet.Cells[rowIndex++,1].Value = "1  Reflects specific noncoupon project data only -- as indicated on line 5.";
						sheet.Cells[rowIndex++,1].Value = "1  Reflects noncoupon issuance totals for the state (EBT, PCO, SSI, WRI -- coupon and cash).";
						break;
					     
					case BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS:
						sheet.Cells[rowIndex++,1].Value = "1  Reflects the state total of all data (FSP and all demonstration projects -- coupon and cash, noncoupon data from FNS-388).";
						break;
				}
			}
		
		}*/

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
		
		private DataSet GetProgramsByBenefitType(bool IsCoupon, string LocationId, string CYMonthStart, string CYMonthEnd)
		{
			string sql, sqlBenefitType;
			string sqlProgramIdList = "";
			
			if (IsCoupon)
				sqlBenefitType = "BenefitId = 'FS'";
			else
				sqlBenefitType = "BenefitId IN ('CA','EB','FP')";

			if (ProgramIdList != "")
				sqlProgramIdList = " AND P.ProgramId IN (" + ProgramIdList + ")";
			
			if (LocationId == "X")	// X
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " +
					"AND APFW.FormId IN ('46') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd" +
					sqlProgramIdList;
			}
			else if (Convert.ToInt32(LocationId.Length) > 4)	// AgencyId
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TState S, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " + 
					"AND A.StateId = S.StateId " + 
					"AND A.AgencyId = " + "'"+ LocationId + "'" + " " +
					"AND APFW.FormId IN ('46') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd" +
					sqlProgramIdList;
			}
				

			else if (Convert.ToInt32(LocationId) > 0 && Convert.ToInt32(LocationId.Length) < 4)	// State
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TState S,TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " + 
					"AND A.StateId = S.StateId " + 
					"AND S.StateId = " + LocationId + " " +
					"AND APFW.FormId IN ('46') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd" +
					sqlProgramIdList;
			}
			else if (Convert.ToInt32(LocationId) < 0)	// Region
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TState S, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " +
					"AND A.StateId = S.StateId " +
					"AND S.RegionId = " + LocationId + " " +
					"AND APFW.FormId IN ('46') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd" +
					sqlProgramIdList;
			}
			else
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " + 
					"AND APFW.FormId IN ('46') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd" +
					sqlProgramIdList;
			}

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		private bool IsDatasetNull(DataSet ds)
		{
			bool hasData = false; 

			for (int i=0; i<ds.Tables[0].Rows.Count; i++)
			{
				//check the original CellValue column for NULL value
				if (ds.Tables[0].Rows[i][3] != DBNull.Value)
				{
					hasData = true;
					break;
				}
			}

			return !hasData;
		}

		private SAWorksheet createOneSheet() 
		{

			if (worksheetCount > 1 ) 
				//xlApp.Worksheets[worksheetCount-1].Copy(); 
				xlApp.Worksheets[1].Copy();
		
			SAWorksheet sheet = xlApp.Worksheets[worksheetCount];
			sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,49,13); 
			sheet.ShowGridlines = 0;
            //SetFooter(sheet);
			return sheet; 
		}

		private string GetMonthAbbreviation (object Month)
		{
			switch (Convert.ToInt32(Month))
			{
				case 1: return "Jan"; 
				case 2: return "Feb"; 
				case 3: return "Mar"; 
				case 4: return "Apr"; 
				case 5: return "May"; 
				case 6: return "Jun"; 
				case 7: return "Jul"; 
				case 8: return "Aug"; 
				case 9: return "Sep"; 
				case 10: return "Oct"; 
				case 11: return "Nov"; 
				case 12: return "Dec"; 
				default:  return ""; 
			}
		}

		private string GetProjectList()
		{
			if (this.ProjectIn.IndexOf("ALL") >= 0)
			{
				return "";
			}
			else
			{
				string benefitIdList = "", programIdList = "";
				string[] projectIn = this.ProjectIn.Split(new Char[]{','});
				for (int i=0; i<projectIn.Length; i++)
				{
					if (projectIn[i].Length == 2)
					{
						benefitIdList += "'" + projectIn[i] + "',";	
					}
					else if (projectIn[i].Length > 0)
					{
						programIdList += "'" + projectIn[i] + "',";
					}
				}
				if (programIdList != "") programIdList = programIdList.Substring(0, programIdList.Length - 1);

				if (benefitIdList != "")
				{
					benefitIdList = benefitIdList.Substring(0, benefitIdList.Length - 1);

					string sql = "SELECT BenefitId, ProgramId " +
						"FROM TProgram " +
						"WHERE BenefitId IN (" + benefitIdList + ") ";
					if (programIdList != "")
						sql += "OR ProgramId IN (" + programIdList + ") ";
					sql += "ORDER BY BenefitId, ProgramId";
					SqlDataReader dr =  SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					programIdList = "";
					while (dr.Read())
					{
						programIdList += "'" + dr[1].ToString() + "',";
					}
					programIdList = programIdList.Substring(0, programIdList.Length - 1);
				}

				return programIdList;
			}
		}

		public void SetFooter(SAWorksheet sheet) 
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.CenterFooter = "&8Page &P of &N";
			//sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
			
		}

		protected override void GetTimeList() 
		{		
		}

		protected override void GetLocationList() 
		{		
		}
	}
}
