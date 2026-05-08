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

	public class NdbFSPA010R1 : NdbReport 
	{
		string errorString = "There is no data for the selected criteria.";
		private int Componenttotal=0;
		private int CatExempttotal=0,IndvlExempttotal=0;
	
		protected string[] timeArray;
		//string CYMonthStart, CYMonthEnd;
			
		private string sqlTime, sqlLocation;
		private string Firstquarter,Secondquarter,Thirdquarter,Fourthquarter;
		private string Fiscalquarter1,Fiscalquarter2,Fiscalquarter3;
		int worksheetCount;
		new private int FiscalYear;
		new private int FiscalQuarter;

		string Note1 = "NOTE: Monthly Information Reported Quarterly on FNS - 583";
		string Note2 = "# R = Revised Data";
		string Note3 = "* = FNS-583 form for indicated month has not been submitted";
				
		SAWorksheet sheet;
			
		DataSet dataRevision;
		
					
		
		public NdbFSPA010R1() 
		{
			this.ReportName = "FSPA010R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			string sql,Region, State, WorksheetName,StateId,Statename,sql1;
			string ElementList = "(33001,33002,33003,33004,33007,33010,33013,33016,33019,33022,33025,33028,33031,33034,33037,33040,33043,33046)"; 
			string ElementListcheck = "(33001,33002,33003,33004,33007,33010,33013,33016,33019,33022,33025,33028,33031,33034,33037,33040,33043,33046, 33049,33065,33054,33056)"; 

			sql = "SELECT RegionId, Name, Shortname from TRegion where regionid <> -1";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			FiscalYear = Convert.ToInt32(timeStr.Substring(0,4));
			FiscalQuarter = Convert.ToInt32(timeStr.Substring(5,1));
							
								
			FYHeader = "                   FISCAL YEAR " + FiscalYear.ToString() + " THRU " + "QUARTER (" + FiscalQuarter.ToString() + ")" ;
			Fiscalquarter1 = Convert.ToString(FiscalQuarter - 1);
			Fiscalquarter2 = Convert.ToString(FiscalQuarter - 2);
			Fiscalquarter3 = Convert.ToString(FiscalQuarter - 3);

			if (FiscalQuarter == 1)
			{
				sqlTime = "FiscalYear = " + FiscalYear + " and fiscalquarter = " + FiscalQuarter;
			}
			else if (FiscalQuarter == 2)
			{
				sqlTime = "FiscalYear = " + FiscalYear + " and (fiscalquarter = " + Fiscalquarter1 + " or fiscalquarter = " + FiscalQuarter+")";
			}
			else if (FiscalQuarter == 3)
			{
				sqlTime = "FiscalYear = " + FiscalYear + " and (fiscalquarter = " + Fiscalquarter2 + " or fiscalquarter = " + Fiscalquarter1 +" or fiscalquarter = " + FiscalQuarter + ")";
			}
			else if (FiscalQuarter == 4)
			{
				sqlTime = "FiscalYear = " + FiscalYear + " and (fiscalquarter = " + Fiscalquarter3 + " or fiscalquarter = " + Fiscalquarter2+" or fiscalquarter = " + Fiscalquarter1 + " or fiscalquarter = " + FiscalQuarter + ")";
			}
            
			Firstquarter = FiscalYear-1 + "12";
			Secondquarter = FiscalYear + "03";
			Thirdquarter = FiscalYear + "06";
			Fourthquarter = FiscalYear + "09";
			

			//For showing the dataset in Excel sheet:not used here
			//count = 8;
			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA010R1.xlsx", false);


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
						//	State Total
						//
						
						sqlLocation = "StateId = " + StateId;
						//WorksheetName = WorksheetName;
						
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
							FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
						
					}
					//
					//	Region Total
					//
						
					sqlLocation = "RegionId = " + RegionId;
					WorksheetName = RegionShortname;
					State = "";StateId = "";
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
						FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
										
				}
				//
				// US Total
				//
				
				sqlLocation = "";
				WorksheetName = "US";
				//Region = "National Total";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
							
								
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
					sqlLocation = "StateId = " + StateId;
					Statename = drState[1].ToString();
										
					State = "State Name:  " + Statename;
					WorksheetName = drState[2].ToString();
					
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
						FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
					
				}
				//
				//  Region Total
				//
					
				sqlLocation = "RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dtRegion, locationStr);
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
							
				//
				// US Total
				//
					
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
					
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
				//	State Total
				//
					
				sqlLocation = "StateId = " + locationStr;

				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);

				//
				//	Region Total
				//
				
				sqlLocation = "RegionId = " + RegionId;
				WorksheetName = RegionShortname;
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
				
				//
				// US Total
				//
					
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
			}
			else 
			{	//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					FiscalYear,FiscalQuarter,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId,ElementList,ElementListcheck);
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
					}
				}
			   			
			}
						
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			return xlApp;
		}

		private string GetRevision(string sqlTime, string sqlLocation, string ElementList)
		{
			string sqlRevision = "select T1.Cymonth,Case when T2.Revision is null then 0 else T2.Revision End as Revision from " + 
				" (Select cymonth from Tcymonth where " + sqlTime + " ) T1 " + 
				"left outer join " + 
				"(Select distinct Cymonth, right(revisionweight,2) as Revision from $DB$.dbo.TMeasure033 TM " + 
				"where elementid in " + ElementList + " and " + sqlTime;
			if (sqlLocation != "")
				sqlRevision += " and " + sqlLocation;
			sqlRevision += ") T2 on T1.cymonth = T2.cymonth " + 
				"order by t1.cymonth";

			sqlRevision = sqlRevision.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlRevision.ToString();
		}

		private string Getsql(string sqlTime, string sqlLocation,string WorksheetName, 
			string FYHeader, string Region, string State, int FiscalYear,int FiscalQuarter)
		{
			string sqlSR = "Select M.Cymonth,Max(E1) as E1, Max(E2) as E2, Max(E3) as E3, Max(E4) as E4, Max(E5) as E5, Max(E6) as E6, Max(E7) as E7 , " + 
				"Max(E8) as E8, Max(E9) as E9, Max(E10) as E10, Max(E11) as E11, Max(E12) as E12, Max(E13) as E13, Max(E14) as E14, " + 
				"Max(E15) as E15, Max(E16) as E16, Max(E17) as E17, Max(E18) as E18 " + 
				" from " + 
				"(" + 
				"Select New1.Cymonth, " + 
				"CASE WHEN New1.ElementId = 33001 THEN CellValue ELSE 0 END AS E1," + 
				"CASE WHEN New1.ElementId = 33002 THEN CellValue ELSE 0 END AS E2," + 
				"CASE WHEN New1.ElementId = 33003 THEN CellValue ELSE 0 END AS E3," + 
				"CASE WHEN New1.ElementId = 33004 THEN CellValue ELSE 0 END AS E4," + 
				"CASE WHEN New1.ElementId = $Elementid1$ THEN CellValue ELSE 0 END AS E5," + 
				"CASE WHEN New1.ElementId = $Elementid2$ THEN CellValue ELSE 0 END AS E6," + 
				"CASE WHEN New1.ElementId = 33013 THEN CellValue ELSE 0 END AS E7," + 
				"CASE WHEN New1.ElementId = 33016 THEN CellValue ELSE 0 END AS E8," + 
				"CASE WHEN New1.ElementId = 33019 THEN CellValue ELSE 0 END AS E9," + 
				"CASE WHEN New1.ElementId = 33022 THEN CellValue ELSE 0 END AS E10," + 
				"CASE WHEN New1.ElementId = 33025 THEN CellValue ELSE 0 END AS E11," + 
				"CASE WHEN New1.ElementId = 33028 THEN CellValue ELSE 0 END AS E12," + 
				"CASE WHEN New1.ElementId = 33031 THEN CellValue ELSE 0 END AS E13," + 
				"CASE WHEN New1.ElementId = 33034 THEN CellValue ELSE 0 END AS E14," + 
				"CASE WHEN New1.ElementId = 33037 THEN CellValue ELSE 0 END AS E15," + 
				"CASE WHEN New1.ElementId = 33040 THEN CellValue ELSE 0 END AS E16," + 
				"CASE WHEN New1.ElementId = 33043 THEN CellValue ELSE 0 END AS E17," + 
				"CASE WHEN New1.ElementId = 33046 THEN CellValue ELSE 0 END AS E18" + 
				" from " + 
				"(Select T1.cymonth,T3.Elementid from " + 
				"(Select cymonth from Tcymonth where " + sqlTime + " ) T1 " + 
				"Cross join  " + 
				"(Select elementid from Telement where elementid in (33001,33002,33003,33004,$Elementid1$,$Elementid2$,33013,33016,33019,33022,33025,33028,33031,33034,33037,33040,33043,33046) ) T3 " + 
				") New1 " + 
				"Left join " + 
				"(Select Tm.cymonth,sum(tm.cellvalue) Cellvalue,Tm.elementid " + 
				"from $DB$.dbo.TMeasure033 TM where IsSystemestimate <> 1 and Tm.elementid in (33001,33002,33003,33004,$Elementid1$,$Elementid2$,33013,33016,33019,33022,33025,33028,33031,33034,33037,33040,33043,33046) and " + 
				sqlTime;
			if (sqlLocation != "")
				sqlSR += " and " + sqlLocation; 
			sqlSR += " group by Tm.cymonth,Tm.elementid) New2 " + 
				"on New1.cymonth = New2.cymonth and " + 
				"New1.elementid = New2.elementid" + 
				") M " + 
				"Group by M.cymonth " + 
				"Order by M.cymonth Asc";

			if (FiscalYear < 2004)
			{
				sqlSR = sqlSR.Replace("$Elementid1$","33007");
				sqlSR = sqlSR.Replace("$Elementid2$","33010");
			}
			else 
			{
				sqlSR = sqlSR.Replace("$Elementid1$","33059");
				sqlSR = sqlSR.Replace("$Elementid2$","33062");
			}

			sqlSR = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlSR.ToString();
					
		}

		private string Getsqlcheck(string sqlTime, string sqlLocation,string WorksheetName, 
			string FYHeader, string Region, string State, string ElementListcheck)
		{
			string sqlSRcheck = 		
				"Select sum(cellvalue) Cellvalue from $DB$.dbo.TMeasure033 TM where Tm.elementid in " +  
				ElementListcheck + 
				" and TM." + sqlTime;
			if (sqlLocation != "")
				sqlSRcheck += " and " + sqlLocation;
			sqlSRcheck = sqlSRcheck.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlSRcheck.ToString();
		}

        /*
		private string Getpagefour(int FiscalYear,string sqlLocation)
		{
			string sqlpagefour = "SELECT  T5.ETCOMPONENTID, " + 
				"(Case When t5.Etcomponentid = 'OT' then  'zTotal Other Components' else " + 
				"(Case When (CHARINDEX('(',T5.DESCRIPTION) > 0) THEN SUBSTRING(T5.DESCRIPTION,1,CHARINDEX('(',t5.Description)-1) " + 
				"ELSE T5.DESCRIPTION END)end) Description, " + 
				"sum(T3.CELLVALUE) Value " + 
				"FROM " + 
				"(SELECT  * FROM TSUBMISSION583) T1 inner join " + 
				"(SELECT MAX(REVISION) MAXREV,AGENCYID,FORCYMONTH FROM TSUBMISSION583 T2 " + 
				"Where T2.StatusId ='P' And T2.SubmissionTypeId <>'ESTIMATE'  " + 
				"GROUP BY AGENCYID,FORCYMONTH) T2 " + 
				"ON T1.AGENCYID = T2.AGENCYID AND T1.FORCYMONTH = T2.FORCYMONTH " + 
				"AND T1.REVISION = T2.MAXREV  " + 
				"inner join TAgency TA " + 
				"on TA.AGENCYID = T1.AGENCYID " + 
				"INNER JOIN TSTATE TS ON TA.STATEID = TS.STATEID " + 
				"INNER JOIN TSUBMISSIONDATAROW583 T3 " + 
				"ON T1.SUBMISSIONID = T3.SUBMISSIONID AND  T1.FORMID = T3.FORMID " + 
				"INNER JOIN TPROGRAM_FORM_FORMCELL T4 ON T3.FORMID= T4.FORMID " + 
				"AND T3.FORMCELLID = T4.FORMCELLID INNER JOIN TETCOMPONENT T5 " + 
				"ON T3.LOOKUPID = T5.ETCOMPONENTID " + 
				"WHERE T3.FORMID = '583'  AND T1.FORCYMONTH = " + FiscalYear + "09" + 
				" AND T4.ELEMENTID =  $ElementId$";
			if (sqlLocation != "")
				sqlpagefour += " AND TS." + sqlLocation;
			sqlpagefour += "AND T1.SUBMISSIONTYPEID <> 'ESTIMATE' AND T1.STATUSID = 'P' " + 
				"group by T5.DESCRIPTION,T5.ETCOMPONENTID " + 
				"order by t5.description";
			if (FiscalYear > 2003)
				sqlpagefour = sqlpagefour.Replace("$ElementId$","33065");
			else 
				sqlpagefour = sqlpagefour.Replace("$ElementId$","33049");

			sqlpagefour = sqlpagefour.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlpagefour.ToString();
		}
        
				
		//For the categorical Exemptions and Individual Exemptions:
		private string GetpagefourCE(int FiscalYear,string sqlLocation,int ElementId)
		{
			string sqlpagefourCE = "SELECT  T5.ETExemptID, " + 
				"(Case When t5.etExemptid = 'OT' then  'zTotal Other Components' else " + 
				"(Case When (CHARINDEX('(',T5.DESCRIPTION) > 0) THEN SUBSTRING(T5.DESCRIPTION,1,CHARINDEX('(',t5.Description)-1) " + 
				"ELSE T5.DESCRIPTION END)end) Description,sum(T3.CELLVALUE) Value " + 
				"FROM " + 
				"(SELECT  * FROM TSUBMISSION583) T1 inner join " + 
				"(SELECT MAX(REVISION) MAXREV,AGENCYID,FORCYMONTH FROM TSUBMISSION583 T2 " + 
				"Where T2.StatusId ='P' And T2.SubmissionTypeId <>'ESTIMATE'  " + 
				"GROUP BY AGENCYID,FORCYMONTH) T2 " + 
				"ON T1.AGENCYID = T2.AGENCYID AND T1.FORCYMONTH = T2.FORCYMONTH " + 
				"AND T1.REVISION = T2.MAXREV  " + 
				"inner join TAgency TA " + 
				"on TA.AGENCYID = T1.AGENCYID " + 
				"INNER JOIN TSTATE TS ON TA.STATEID = TS.STATEID " + 
				"INNER JOIN TSUBMISSIONDATAROW583 T3 " + 
				"ON T1.SUBMISSIONID = T3.SUBMISSIONID AND  T1.FORMID = T3.FORMID " + 
				"INNER JOIN TPROGRAM_FORM_FORMCELL T4 ON T3.FORMID= T4.FORMID " + 
				"AND T3.FORMCELLID = T4.FORMCELLID INNER JOIN TETExempt T5 " + 
				"ON T3.LOOKUPID = T5.ETExemptID " + 
				"WHERE T3.FORMID = '583'  AND T1.FORCYMONTH = " + FiscalYear + "09" + 
				" AND T4.ELEMENTID = " + ElementId;
			if (sqlLocation != "")
				sqlpagefourCE += "AND TS." + sqlLocation;
			sqlpagefourCE += " AND T1.SUBMISSIONTYPEID <> 'ESTIMATE' AND T1.STATUSID = 'P' " + 
				"group by T5.DESCRIPTION,T5.ETExemptID " + 
				"order by t5.description";

			sqlpagefourCE = sqlpagefourCE.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlpagefourCE.ToString();
		}
        */
        
        //CR 2202
        private string Getpagefour(int FiscalYear, string sqlLocation)
        {
            string sqlpagefour = "SELECT  T5.LookupId as ETCOMPONENTID, " +
                "(Case When t5.LookupId = 'OT' then  'zTotal Other Components' else " +
                "(Case When (CHARINDEX('(',T5.DESCRIPTION) > 0) THEN SUBSTRING(T5.DESCRIPTION,1,CHARINDEX('(',t5.Description)-1) " +
                "ELSE T5.DESCRIPTION END)end) Description, " +
                "sum(T3.CELLVALUE) Value " +
                "FROM " +
                "(SELECT  * FROM TSUBMISSION583) T1 inner join " +
                "(SELECT MAX(REVISION) MAXREV,AGENCYID,FORCYMONTH FROM TSUBMISSION583 T2 " +
                "Where T2.StatusId ='P' And T2.SubmissionTypeId <>'ESTIMATE'  " +
                "GROUP BY AGENCYID,FORCYMONTH) T2 " +
                "ON T1.AGENCYID = T2.AGENCYID AND T1.FORCYMONTH = T2.FORCYMONTH " +
                "AND T1.REVISION = T2.MAXREV  " +
                "inner join TAgency TA " +
                "on TA.AGENCYID = T1.AGENCYID " +
                "INNER JOIN TSTATE TS ON TA.STATEID = TS.STATEID " +
                "INNER JOIN TSUBMISSIONDATAROW583 T3 " +
                "ON T1.SUBMISSIONID = T3.SUBMISSIONID AND  T1.FORMID = T3.FORMID " +
                "INNER JOIN TPROGRAM_FORM_FORMCELL T4 ON T3.FORMID= T4.FORMID " +
                "AND T3.FORMCELLID = T4.FORMCELLID INNER JOIN TLookup T5 ON T3.LookupId = T5.LookupId  AND T5.LookupTypeId IN ('ETC','ETX','ETI') AND (" + FiscalYear + "09 BETWEEN T5.CYMonthStart AND T5.CYMonthEnd)" +
                "WHERE T3.FORMID = '583'  AND T1.FORCYMONTH = " + FiscalYear + "09" +
                " AND T4.ELEMENTID =  $ElementId$";
            if (sqlLocation != "")
                sqlpagefour += " AND TS." + sqlLocation;
            sqlpagefour += "AND T1.SUBMISSIONTYPEID <> 'ESTIMATE' AND T1.STATUSID = 'P' " +
                "group by T5.DESCRIPTION,T5.LookupId " +
                "order by t5.description";
            if (FiscalYear > 2003)
                sqlpagefour = sqlpagefour.Replace("$ElementId$", "33065");
            else
                sqlpagefour = sqlpagefour.Replace("$ElementId$", "33049");

            sqlpagefour = sqlpagefour.Replace("$DB$", SqlAccess.SqlDB_Analysis);
            return sqlpagefour.ToString();
        }


        //For the categorical Exemptions and Individual Exemptions:
        private string GetpagefourCE(int FiscalYear, string sqlLocation, int ElementId)
        {
            string sqlpagefourCE = "SELECT  T5.LookupId as ETExemptID, " +
                "(Case When t5.LookupId = 'OT' then  'zTotal Other Components' else " +
                "(Case When (CHARINDEX('(',T5.DESCRIPTION) > 0) THEN SUBSTRING(T5.DESCRIPTION,1,CHARINDEX('(',t5.Description)-1) " +
                "ELSE T5.DESCRIPTION END)end) Description,sum(T3.CELLVALUE) Value " +
                "FROM " +
                "(SELECT  * FROM TSUBMISSION583) T1 inner join " +
                "(SELECT MAX(REVISION) MAXREV,AGENCYID,FORCYMONTH FROM TSUBMISSION583 T2 " +
                "Where T2.StatusId ='P' And T2.SubmissionTypeId <>'ESTIMATE'  " +
                "GROUP BY AGENCYID,FORCYMONTH) T2 " +
                "ON T1.AGENCYID = T2.AGENCYID AND T1.FORCYMONTH = T2.FORCYMONTH " +
                "AND T1.REVISION = T2.MAXREV  " +
                "inner join TAgency TA " +
                "on TA.AGENCYID = T1.AGENCYID " +
                "INNER JOIN TSTATE TS ON TA.STATEID = TS.STATEID " +
                "INNER JOIN TSUBMISSIONDATAROW583 T3 " +
                "ON T1.SUBMISSIONID = T3.SUBMISSIONID AND  T1.FORMID = T3.FORMID " +
                "INNER JOIN TPROGRAM_FORM_FORMCELL T4 ON T3.FORMID= T4.FORMID " +
                "AND T3.FORMCELLID = T4.FORMCELLID INNER JOIN TLookup T5 ON T3.LookupId = T5.LookupId  AND T5.LookupTypeId IN ('ETC','ETX','ETI') AND (" + FiscalYear + "09 BETWEEN T5.CYMonthStart AND T5.CYMonthEnd)" +
                "WHERE T3.FORMID = '583'  AND T1.FORCYMONTH = " + FiscalYear + "09" +
                " AND T4.ELEMENTID = " + ElementId;
            if (sqlLocation != "")
                sqlpagefourCE += "AND TS." + sqlLocation;
            sqlpagefourCE += " AND T1.SUBMISSIONTYPEID <> 'ESTIMATE' AND T1.STATUSID = 'P' " +
                "group by T5.DESCRIPTION,T5.LookupId " +
                "order by t5.description";

            sqlpagefourCE = sqlpagefourCE.Replace("$DB$", SqlAccess.SqlDB_Analysis);
            return sqlpagefourCE.ToString();
        }


		private void BindData(string sqlTime, string sqlLocation, string WorksheetName, 
			string FYHeader, string Region, string State, int FiscalYear,int FiscalQuarter,
			string Firstquarter,string Secondquarter,string Thirdquarter,string Fourthquarter,string StateId,string ElementList, string ElementListcheck)
		{
			string GetData,DataAvailabilty,stringRevision,stringpagefour,stringpagefourCE,stringpagefourOE;
			
			GetData = Getsql(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, FiscalYear,FiscalQuarter);
			DataAvailabilty = Getsqlcheck(sqlTime, sqlLocation,WorksheetName, FYHeader,  Region,  State, ElementListcheck);
			stringRevision = GetRevision(sqlTime, sqlLocation, ElementList);
			//page 4
			stringpagefour = Getpagefour(FiscalYear, sqlLocation);
			
			
			stringpagefourCE = GetpagefourCE(FiscalYear,sqlLocation,33054);
			stringpagefourOE = GetpagefourCE(FiscalYear,sqlLocation,33056);
						
			DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData);
			DataSet dataSRcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, DataAvailabilty);	
			if (sqlLocation.IndexOf("State") >= 0)
				dataRevision = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, stringRevision);	
			
			//page 4
			DataSet dspage4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, stringpagefour);//component dataset
			
			DataSet dspage4CE = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, stringpagefourCE);//categorical exemption dataset
			DataSet dspage4OE = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, stringpagefourOE);//Individual exemption dataset

			int rowcountCE = dspage4CE.Tables[0].Rows.Count;
			int rowcountOE = dspage4OE.Tables[0].Rows.Count;
						
			if (dataSRcheck.Tables[0].Rows[0][0] != DBNull.Value)
			{
				worksheetCount++;
				sheet = createOneSheet();
				sheet.Name= WorksheetName;
				// Report Header:	
				sheet.Cells[3,1].Value = Region;
				sheet.Cells[4,1].Value = State;
				sheet.Cells[3,4].Value = FYHeader;
				sheet.Cells[1,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				
				/*for (int i=5;i<10;i++)
				{sheet.Cells[9,i].Format.Number = "(#,##0);(#,##0)";}

				sheet.Cells[89,5].Format.Number = "(#,##0);(#,##0)";
				sheet.Cells[89,7].Format.Number = "(#,##0);(#,##0)";
				sheet.Cells[9,5].Value = 4;
				sheet.Cells[9,6].Value = 5;
				sheet.Cells[9,7].Value = 6;
				sheet.Cells[9,8].Value = 7;
				sheet.Cells[9,9].Value = 8;
				sheet.Cells[89,5].Value = 11;
				sheet.Cells[89,7].Value = 12;*/
				sheet.Cells[43,1].Value = Region;
				sheet.Cells[44,1].Value = State;
				sheet.Cells[43,4].Value = FYHeader;
				sheet.Cells[41,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[42,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[83,1].Value = Region;
				sheet.Cells[84,1].Value = State;
				sheet.Cells[83,4].Value = FYHeader;
				sheet.Cells[81,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[82,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
                
				
				if (sqlLocation.IndexOf("Region") >= 0)
				{
					sheet.Cells[4,1].Value = "Regional Total";
					sheet.Cells[4,4].Value = "                        REGIONAL SUMMARY REPORT";
					sheet.Cells[44,1].Value = "Regional Total";
					sheet.Cells[44,4].Value = "                        REGIONAL SUMMARY REPORT";
					sheet.Cells[84,1].Value = "Regional Total";
					sheet.Cells[84,4].Value = "                        REGIONAL SUMMARY REPORT";}

				
				if (FiscalQuarter == 1 || FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					if (sqlLocation.IndexOf("State") >= 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[0][1]) != 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[0][1]) != 99)
					{
						//All pages
						sheet.Cells[10,1].Value = "R OCTOBER";
						sheet.Cells[11,1].Value = "R NOVEMBER";
						sheet.Cells[12,1].Value = "R DECEMBER";
						sheet.Cells[14,1].Value = "1ST QUARTER";
						sheet.Cells[50,1].Value = "R OCTOBER";
						sheet.Cells[51,1].Value = "R NOVEMBER";
						sheet.Cells[52,1].Value = "R DECEMBER";
						sheet.Cells[54,1].Value = "1ST QUARTER";
						sheet.Cells[90,1].Value = "R OCTOBER";
						sheet.Cells[91,1].Value = "R NOVEMBER";
						sheet.Cells[92,1].Value = "R DECEMBER";
						sheet.Cells[94,1].Value = "1ST QUARTER";
					}
					else 
					{
						sheet.Cells[10,1].Value = "OCTOBER";
						sheet.Cells[11,1].Value = "NOVEMBER";
						sheet.Cells[12,1].Value = "DECEMBER";
						sheet.Cells[14,1].Value = "1ST QUARTER";
						sheet.Cells[50,1].Value = "OCTOBER";
						sheet.Cells[51,1].Value = "NOVEMBER";
						sheet.Cells[52,1].Value = "DECEMBER";
						sheet.Cells[54,1].Value = "1ST QUARTER";
						sheet.Cells[90,1].Value = "OCTOBER";
						sheet.Cells[91,1].Value = "NOVEMBER";
						sheet.Cells[92,1].Value = "DECEMBER";
						sheet.Cells[94,1].Value = "1ST QUARTER";
					}
				}
				if (FiscalQuarter == 1)
				{
					sheet.Cells[16,1].Value = "YEAR TO DATE";
					sheet.Cells[56,1].Value = "YEAR TO DATE";
					sheet.Cells[96,1].Value = "YEAR TO DATE";
					sheet.Cells[20,1].Value = Note1;
					sheet.Cells[21,1].Value = Note2;
					sheet.Cells[22,1].Value = Note3;
					sheet.Cells[58,1].Value = Note1;
					sheet.Cells[59,1].Value = Note2;
					sheet.Cells[60,1].Value = Note3;
					sheet.Cells[98,1].Value = Note1;
					sheet.Cells[99,1].Value = Note2;
					sheet.Cells[100,1].Value = Note3;
				}
				if (FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					if (sqlLocation.IndexOf("State") >= 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[3][1]) != 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[3][1]) != 99)
					{
						sheet.Cells[16,1].Value = "R JANUARY";
						sheet.Cells[17,1].Value = "R FEBRUARY";
						sheet.Cells[18,1].Value = "R MARCH";
						sheet.Cells[20,1].Value = "2ND QUARTER";
						sheet.Cells[56,1].Value = "R JANUARY";
						sheet.Cells[57,1].Value = "R FEBRUARY";
						sheet.Cells[58,1].Value = "R MARCH";
						sheet.Cells[60,1].Value = "2ND QUARTER";
						sheet.Cells[96,1].Value = "R JANUARY";
						sheet.Cells[97,1].Value = "R FEBRUARY";
						sheet.Cells[98,1].Value = "R MARCH";
						sheet.Cells[100,1].Value = "2ND QUARTER";
					}
					else 
					{
						sheet.Cells[16,1].Value = "JANUARY";
						sheet.Cells[17,1].Value = "FEBRUARY";
						sheet.Cells[18,1].Value = "MARCH";
						sheet.Cells[20,1].Value = "2ND QUARTER";
						sheet.Cells[56,1].Value = "JANUARY";
						sheet.Cells[57,1].Value = "FEBRUARY";
						sheet.Cells[58,1].Value = "MARCH";
						sheet.Cells[60,1].Value = "2ND QUARTER";
						sheet.Cells[96,1].Value = "JANUARY";
						sheet.Cells[97,1].Value = "FEBRUARY";
						sheet.Cells[98,1].Value = "MARCH";
						sheet.Cells[100,1].Value = "2ND QUARTER";
					}
				}
				if (FiscalQuarter == 2)
				{
					sheet.Cells[22,1].Value = "YEAR TO DATE";
					sheet.Cells[62,1].Value = "YEAR TO DATE";
					sheet.Cells[102,1].Value = "YEAR TO DATE";
					sheet.Cells[26,1].Value = Note1;
					sheet.Cells[27,1].Value = Note2;
					sheet.Cells[28,1].Value = Note3;
					sheet.Cells[66,1].Value = Note1;
					sheet.Cells[67,1].Value = Note2;
					sheet.Cells[68,1].Value = Note3;
					sheet.Cells[106,1].Value = Note1;
					sheet.Cells[107,1].Value = Note2;
					sheet.Cells[108,1].Value = Note3;
				}

				if (FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					if (sqlLocation.IndexOf("State") >= 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[6][1]) != 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[6][1]) != 99)
					{
						sheet.Cells[22,1].Value = "R APRIL";
						sheet.Cells[23,1].Value = "R MAY";
						sheet.Cells[24,1].Value = "R JUNE";
						sheet.Cells[26,1].Value = "3RD QUARTER";

						sheet.Cells[62,1].Value = "R APRIL";
						sheet.Cells[63,1].Value = "R MAY";
						sheet.Cells[64,1].Value = "R JUNE";
						sheet.Cells[66,1].Value = "3RD QUARTER";

						sheet.Cells[102,1].Value = "R APRIL";
						sheet.Cells[103,1].Value = "R MAY";
						sheet.Cells[104,1].Value = "R JUNE";
						sheet.Cells[106,1].Value = "3RD QUARTER";
					}
						//All pages
					else 
					{
						sheet.Cells[22,1].Value = "APRIL";
						sheet.Cells[23,1].Value = "MAY";
						sheet.Cells[24,1].Value = "JUNE";
						sheet.Cells[26,1].Value = "3RD QUARTER";

						sheet.Cells[62,1].Value = "APRIL";
						sheet.Cells[63,1].Value = "MAY";
						sheet.Cells[64,1].Value = "JUNE";
						sheet.Cells[66,1].Value = "3RD QUARTER";

						sheet.Cells[102,1].Value = "APRIL";
						sheet.Cells[103,1].Value = "MAY";
						sheet.Cells[104,1].Value = "JUNE";
						sheet.Cells[106,1].Value = "3RD QUARTER";
					}
				}
				if (FiscalQuarter == 3)
				{
					sheet.Cells[28,1].Value = "YEAR TO DATE";
					sheet.Cells[32,1].Value = Note1;
					sheet.Cells[33,1].Value = Note2;
					sheet.Cells[34,1].Value = Note3;
					sheet.Cells[68,1].Value = "YEAR TO DATE";
					sheet.Cells[72,1].Value = Note1;
					sheet.Cells[73,1].Value = Note2;
					sheet.Cells[74,1].Value = Note3;
					sheet.Cells[108,1].Value = "YEAR TO DATE";
					sheet.Cells[112,1].Value = Note1;
					sheet.Cells[113,1].Value = Note2;
					sheet.Cells[114,1].Value = Note3;
				}

				if (FiscalQuarter == 4)
				{
					if (sqlLocation.IndexOf("State") >= 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[9][1]) != 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[9][1]) != 99)
					{
						sheet.Cells[28,1].Value = "R JULY";
						sheet.Cells[29,1].Value = "R AUGUST";
						sheet.Cells[30,1].Value = "R SEPTEMBER";
						sheet.Cells[32,1].Value = "4TH QUARTER";

						sheet.Cells[68,1].Value = "R JULY";
						sheet.Cells[69,1].Value = "R AUGUST";
						sheet.Cells[70,1].Value = "R SEPTEMBER";
						sheet.Cells[72,1].Value = "4TH QUARTER";

						sheet.Cells[108,1].Value = "R JULY";
						sheet.Cells[109,1].Value = "R AUGUST";
						sheet.Cells[110,1].Value = "R SEPTEMBER";
						sheet.Cells[112,1].Value = "4TH QUARTER";

						sheet.Cells[34,1].Value = "R YEAR TO DATE";
						sheet.Cells[36,1].Value = Note1;
						sheet.Cells[37,1].Value = Note2;
						sheet.Cells[38,1].Value = Note3;
						sheet.Cells[74,1].Value = "R YEAR TO DATE";
						sheet.Cells[76,1].Value = Note1;
						sheet.Cells[77,1].Value = Note2;
						sheet.Cells[78,1].Value = Note3;
						sheet.Cells[114,1].Value = "R YEAR TO DATE";
						sheet.Cells[116,1].Value = Note1;
						sheet.Cells[117,1].Value = Note2;
						sheet.Cells[118,1].Value = Note3;
					}
					else 
					{
						sheet.Cells[28,1].Value = "JULY";
						sheet.Cells[29,1].Value = "AUGUST";
						sheet.Cells[30,1].Value = "SEPTEMBER";
						sheet.Cells[32,1].Value = "4TH QUARTER";

						sheet.Cells[68,1].Value = "JULY";
						sheet.Cells[69,1].Value = "AUGUST";
						sheet.Cells[70,1].Value = "SEPTEMBER";
						sheet.Cells[72,1].Value = "4TH QUARTER";

						sheet.Cells[108,1].Value = "JULY";
						sheet.Cells[109,1].Value = "AUGUST";
						sheet.Cells[110,1].Value = "SEPTEMBER";
						sheet.Cells[112,1].Value = "4TH QUARTER";

						sheet.Cells[34,1].Value = "YEAR TO DATE";
						sheet.Cells[36,1].Value = Note1;
						sheet.Cells[37,1].Value = Note2;
						sheet.Cells[38,1].Value = Note3;
						sheet.Cells[74,1].Value = "YEAR TO DATE";
						sheet.Cells[76,1].Value = Note1;
						sheet.Cells[77,1].Value = Note2;
						sheet.Cells[78,1].Value = Note3;
						sheet.Cells[114,1].Value = "YEAR TO DATE";
						sheet.Cells[116,1].Value = Note1;
						sheet.Cells[117,1].Value = Note2;
						sheet.Cells[118,1].Value = Note3;
					}
					if (sqlLocation.IndexOf("State") >= 0 && ((Convert.ToInt32(dataRevision.Tables[0].Rows[0][1]) != 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[0][1]) != 99) || 
						(Convert.ToInt32(dataRevision.Tables[0].Rows[3][1]) != 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[3][1]) != 99) || 
						(Convert.ToInt32(dataRevision.Tables[0].Rows[9][1]) != 0 && Convert.ToInt32(dataRevision.Tables[0].Rows[9][1]) != 99)))
					{
						sheet.Cells[34,1].Value = "R YEAR TO DATE";
						sheet.Cells[74,1].Value = "R YEAR TO DATE";
						sheet.Cells[114,1].Value = "R YEAR TO DATE";
					}
				}
                
				//1st page
				for (int i=0;i<8;i++)
				{
					//1st quarter
					if (FiscalQuarter == 1 || FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
					{
						if (FiscalYear > 2003)
						{
							for (int j=0;j<4;j++)
							{
								sheet.Cells[10,2+j].Value = dataSR.Tables[0].Rows[0][j+1];
							}
							for (int j=5;j<8;j++)
							{
								sheet.Cells[10,2+j].Value = dataSR.Tables[0].Rows[0][j+1];
							}
							//For placement of the 5th col october data in the 3B column for october.
							sheet.Cells[10,3].Value = dataSR.Tables[0].Rows[0][5];
							//For placement of the other 2 rows in the 1st quarter.
							sheet.Cells[11,2+i].Value = dataSR.Tables[0].Rows[1][i+1];
							sheet.Cells[12,2+i].Value = dataSR.Tables[0].Rows[2][i+1];

							sheet.Cells[10,4].Value = Convert.ToInt32(sheet.Cells[10,2].Value) - Convert.ToInt32(sheet.Cells[10,3].Value);
                            if (sheet.Cells[11, 3].Value.ToString().Trim().Length == 0)
                                sheet.Cells[11, 3].Value = 0;
                            if (sheet.Cells[11, 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[11, 2].Value = 0;
							sheet.Cells[11,4].Value = Convert.ToInt32(sheet.Cells[11,2].Value) - Convert.ToInt32(sheet.Cells[11,3].Value);
                            if (sheet.Cells[12, 3].Value.ToString().Trim().Length == 0)
                                sheet.Cells[12, 3].Value = 0;
                            if (sheet.Cells[12, 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[12, 2].Value = 0;
							    sheet.Cells[12,4].Value = Convert.ToInt32(sheet.Cells[12,2].Value) - Convert.ToInt32(sheet.Cells[12,3].Value);
						}
							//old
						else
						{
							for (int j=0;j<3;j++)
							{sheet.Cells[10+j,2+i].Value = dataSR.Tables[0].Rows[0+j][i+1];					
							}							
						}
						//Total
                        if (sheet.Cells[10, 2 + i].Value.ToString().Trim().Length == 0)
                            sheet.Cells[10, 2 + i].Value = 0;
                        if (sheet.Cells[11, 2 + i].Value.ToString().Trim().Length == 0)
                            sheet.Cells[11, 2 + i].Value = 0;
                        if (sheet.Cells[12, 2 + i].Value.ToString().Trim().Length == 0)
                            sheet.Cells[12, 2 + i].Value = 0;
						sheet.Cells[14,2+i].Value = Convert.ToInt32(sheet.Cells[10,2+i].Value) + Convert.ToInt32(sheet.Cells[11,2+i].Value) + Convert.ToInt32(sheet.Cells[12,2+i].Value) ;
					}
					//2nd quarter
					if (FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
					{
						sheet.Cells[16,2+i].Value = dataSR.Tables[0].Rows[3][i+1];
						sheet.Cells[17,2+i].Value = dataSR.Tables[0].Rows[4][i+1];
						sheet.Cells[18,2+i].Value = dataSR.Tables[0].Rows[5][i+1];

						//Totals
						sheet.Cells[20,2+i].Value = Convert.ToInt32(sheet.Cells[16,2+i].Value) + Convert.ToInt32(sheet.Cells[17,2+i].Value) + Convert.ToInt32(sheet.Cells[18,2+i].Value) ;
					}
					//3rd quarter
					if (FiscalQuarter == 3 || FiscalQuarter == 4)
					{
						sheet.Cells[22,2+i].Value = dataSR.Tables[0].Rows[6][i+1];
						sheet.Cells[23,2+i].Value = dataSR.Tables[0].Rows[7][i+1];
						sheet.Cells[24,2+i].Value = dataSR.Tables[0].Rows[8][i+1];

						//Totals
						sheet.Cells[26,2+i].Value = Convert.ToInt32(sheet.Cells[22,2+i].Value) + Convert.ToInt32(sheet.Cells[23,2+i].Value) + Convert.ToInt32(sheet.Cells[24,2+i].Value) ;
					}
					//4th quarter
					if (FiscalQuarter == 4)
					{
						sheet.Cells[28,2+i].Value = dataSR.Tables[0].Rows[9][i+1];
						sheet.Cells[29,2+i].Value = dataSR.Tables[0].Rows[10][i+1];
						sheet.Cells[30,2+i].Value = dataSR.Tables[0].Rows[11][i+1];

						//Totals
						sheet.Cells[32,2+i].Value = Convert.ToInt32(sheet.Cells[28,2+i].Value) + Convert.ToInt32(sheet.Cells[29,2+i].Value) + Convert.ToInt32(sheet.Cells[30,2+i].Value) ;
					}
					//YTD:
                    if (sheet.Cells[14, 2 + i].Value.ToString().Trim().Length != 0&&sheet.Cells[20, 2 + i].Value.ToString().Trim().Length != 0&&sheet.Cells[26, 2 + i].Value.ToString().Trim().Length != 0&&sheet.Cells[32, 2 + i].Value.ToString().Trim().Length != 0)
                    {
    
					if (sheet.Cells[14, 2 + i].Value.ToString().Trim().Length == 0)
                        sheet.Cells[14, 2 + i].Value = 0;
                    if (sheet.Cells[20, 2 + i].Value.ToString().Trim().Length == 0)
                        sheet.Cells[20, 2 + i].Value = 0;
                    if (sheet.Cells[26, 2 + i].Value.ToString().Trim().Length == 0)
                        sheet.Cells[26, 2 + i].Value = 0;
                    if (sheet.Cells[32, 2 + i].Value.ToString().Trim().Length == 0)
                        sheet.Cells[32, 2 + i].Value = 0;
                    if (FiscalQuarter == 1)
                   		sheet.Cells[16,2+i].Value = Convert.ToInt32(sheet.Cells[14,2+i].Value) + Convert.ToInt32(sheet.Cells[20,2+i].Value) + Convert.ToInt32(sheet.Cells[26,2+i].Value) + Convert.ToInt32(sheet.Cells[32,2+i].Value);
					if (FiscalQuarter == 2)
						sheet.Cells[22,2+i].Value = Convert.ToInt32(sheet.Cells[14,2+i].Value) + Convert.ToInt32(sheet.Cells[20,2+i].Value) + Convert.ToInt32(sheet.Cells[26,2+i].Value) + Convert.ToInt32(sheet.Cells[32,2+i].Value);
					if (FiscalQuarter == 3)
						sheet.Cells[28,2+i].Value = Convert.ToInt32(sheet.Cells[14,2+i].Value) + Convert.ToInt32(sheet.Cells[20,2+i].Value) + Convert.ToInt32(sheet.Cells[26,2+i].Value) + Convert.ToInt32(sheet.Cells[32,2+i].Value);
					if (FiscalQuarter == 4)
						sheet.Cells[34,2+i].Value = Convert.ToInt32(sheet.Cells[14,2+i].Value) + Convert.ToInt32(sheet.Cells[20,2+i].Value) + Convert.ToInt32(sheet.Cells[26,2+i].Value) + Convert.ToInt32(sheet.Cells[32,2+i].Value);
                    }
				}
				//2nd page
				//1st quarter
				if (FiscalQuarter == 1 || FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					for (int i=0;i<2;i++)
					{
						sheet.Cells[50,3+i].Value = dataSR.Tables[0].Rows[0][i+9];
						sheet.Cells[51,3+i].Value = dataSR.Tables[0].Rows[1][i+9];
						sheet.Cells[52,3+i].Value = dataSR.Tables[0].Rows[2][i+9];

						sheet.Cells[54,3+i].Value = Convert.ToInt32(sheet.Cells[50,3+i].Value) + Convert.ToInt32(sheet.Cells[51,3+i].Value) + Convert.ToInt32(sheet.Cells[52,3+i].Value) ;
					
					}
					for (int i=0;i<4;i++)
					{
						sheet.Cells[50,6+i].Value = dataSR.Tables[0].Rows[0][i+11];
						sheet.Cells[51,6+i].Value = dataSR.Tables[0].Rows[1][i+11];
						sheet.Cells[52,6+i].Value = dataSR.Tables[0].Rows[2][i+11];

						sheet.Cells[54,6+i].Value = Convert.ToInt32(sheet.Cells[50,6+i].Value) + Convert.ToInt32(sheet.Cells[51,6+i].Value) + Convert.ToInt32(sheet.Cells[52,6+i].Value) ;
					}
					
					
				}
				//2nd quarter
				if (FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					for (int i=0;i<2;i++)
					{
						sheet.Cells[56,3+i].Value = dataSR.Tables[0].Rows[3][i+9];
						sheet.Cells[57,3+i].Value = dataSR.Tables[0].Rows[4][i+9];
						sheet.Cells[58,3+i].Value = dataSR.Tables[0].Rows[5][i+9];

						sheet.Cells[60,3+i].Value = Convert.ToInt32(sheet.Cells[56,3+i].Value) + Convert.ToInt32(sheet.Cells[57,3+i].Value) + Convert.ToInt32(sheet.Cells[58,3+i].Value) ;
					}
					for (int i=0;i<4;i++)
					{
						sheet.Cells[56,6+i].Value = dataSR.Tables[0].Rows[3][i+11];
						sheet.Cells[57,6+i].Value = dataSR.Tables[0].Rows[4][i+11];
						sheet.Cells[58,6+i].Value = dataSR.Tables[0].Rows[5][i+11];

						sheet.Cells[60,6+i].Value = Convert.ToInt32(sheet.Cells[56,6+i].Value) + Convert.ToInt32(sheet.Cells[57,6+i].Value) + Convert.ToInt32(sheet.Cells[58,6+i].Value) ;
					}
					
					
				}
				//3rd quarter
				if (FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					for (int i=0;i<2;i++)
					{
						sheet.Cells[62,3+i].Value = dataSR.Tables[0].Rows[6][i+9];
						sheet.Cells[63,3+i].Value = dataSR.Tables[0].Rows[7][i+9];
						sheet.Cells[64,3+i].Value = dataSR.Tables[0].Rows[8][i+9];

						sheet.Cells[66,3+i].Value = Convert.ToInt32(sheet.Cells[62,3+i].Value) + Convert.ToInt32(sheet.Cells[63,3+i].Value) + Convert.ToInt32(sheet.Cells[64,3+i].Value) ;
					}
					for (int i=0;i<4;i++)
					{
						sheet.Cells[62,6+i].Value = dataSR.Tables[0].Rows[6][i+11];
						sheet.Cells[63,6+i].Value = dataSR.Tables[0].Rows[7][i+11];
						sheet.Cells[64,6+i].Value = dataSR.Tables[0].Rows[8][i+11];

						sheet.Cells[66,6+i].Value = Convert.ToInt32(sheet.Cells[62,6+i].Value) + Convert.ToInt32(sheet.Cells[63,6+i].Value) + Convert.ToInt32(sheet.Cells[64,6+i].Value) ;
			         }								
				}
				//4th quarter
				if (FiscalQuarter == 4)
				{
					for (int i=0;i<2;i++)
					{
						sheet.Cells[68,3+i].Value = dataSR.Tables[0].Rows[9][i+9];
						sheet.Cells[69,3+i].Value = dataSR.Tables[0].Rows[10][i+9];
						sheet.Cells[70,3+i].Value = dataSR.Tables[0].Rows[11][i+9];

						sheet.Cells[72,3+i].Value = Convert.ToInt32(sheet.Cells[68,3+i].Value) + Convert.ToInt32(sheet.Cells[69,3+i].Value) + Convert.ToInt32(sheet.Cells[70,3+i].Value) ;
					}
					for (int i=0;i<4;i++)
					{
						sheet.Cells[68,6+i].Value = dataSR.Tables[0].Rows[9][i+11];
						sheet.Cells[69,6+i].Value = dataSR.Tables[0].Rows[10][i+11];
						sheet.Cells[70,6+i].Value = dataSR.Tables[0].Rows[11][i+11];

						sheet.Cells[72,6+i].Value = Convert.ToInt32(sheet.Cells[68,6+i].Value) + Convert.ToInt32(sheet.Cells[69,6+i].Value) + Convert.ToInt32(sheet.Cells[70,6+i].Value) ;
					}
				}
				//YTD
				if (FiscalQuarter == 1)
				{  
					for (int i=0;i<2;i++)
                    {
                        if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 3 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 3 + i].Value = 0;
                            if (sheet.Cells[60, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 3 + i].Value = 0;
                            if (sheet.Cells[66, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 3 + i].Value = 0;
                            if (sheet.Cells[72, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 3 + i].Value = 0;
                            sheet.Cells[56, 3 + i].Value = Convert.ToInt32(sheet.Cells[54, 3 + i].Value) + Convert.ToInt32(sheet.Cells[60, 3 + i].Value) + Convert.ToInt32(sheet.Cells[66, 3 + i].Value) + Convert.ToInt32(sheet.Cells[72, 3 + i].Value);
                        }
					}
					for (int i=0;i<4;i++)
					{
                        if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 6 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 6 + i].Value = 0;
                            if (sheet.Cells[60, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 6 + i].Value = 0;
                            if (sheet.Cells[66, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 6 + i].Value = 0;
                            if (sheet.Cells[72, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 6 + i].Value = 0;
                            sheet.Cells[56, 6 + i].Value = Convert.ToInt32(sheet.Cells[54, 6 + i].Value) + Convert.ToInt32(sheet.Cells[60, 6 + i].Value) + Convert.ToInt32(sheet.Cells[66, 6 + i].Value) + Convert.ToInt32(sheet.Cells[72, 6 + i].Value);
                        }
					}
				}
				if (FiscalQuarter == 2)
				{
					for (int i=0;i<2;i++)
					{
                        if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 3 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 3 + i].Value = 0;
                            if (sheet.Cells[60, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 3 + i].Value = 0;
                            if (sheet.Cells[66, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 3 + i].Value = 0;
                            if (sheet.Cells[72, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 3 + i].Value = 0;
                            sheet.Cells[62, 3 + i].Value = Convert.ToInt32(sheet.Cells[54, 3 + i].Value) + Convert.ToInt32(sheet.Cells[60, 3 + i].Value) + Convert.ToInt32(sheet.Cells[66, 3 + i].Value) + Convert.ToInt32(sheet.Cells[72, 3 + i].Value);
                        }
						
					}
					for (int i=0;i<4;i++)
					{
                        if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 6 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 6 + i].Value = 0;
                            if (sheet.Cells[60, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 6 + i].Value = 0;
                            if (sheet.Cells[66, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 6 + i].Value = 0;
                            if (sheet.Cells[72, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 6 + i].Value = 0;
                            sheet.Cells[62,6+i].Value = Convert.ToInt32(sheet.Cells[54,6+i].Value) + Convert.ToInt32(sheet.Cells[60,6+i].Value) + Convert.ToInt32(sheet.Cells[66,6+i].Value) + Convert.ToInt32(sheet.Cells[72,6+i].Value);
                        }
						
					}
				}
				if (FiscalQuarter == 3)
				{
                    for (int i = 0; i < 2; i++)
                    {
                        if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 3 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 3 + i].Value = 0;
                            if (sheet.Cells[60, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 3 + i].Value = 0;
                            if (sheet.Cells[66, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 3 + i].Value = 0;
                            if (sheet.Cells[72, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 3 + i].Value = 0;
                            sheet.Cells[68, 3 + i].Value = Convert.ToInt32(sheet.Cells[54, 3 + i].Value) + Convert.ToInt32(sheet.Cells[60, 3 + i].Value) + Convert.ToInt32(sheet.Cells[66, 3 + i].Value) + Convert.ToInt32(sheet.Cells[72, 3 + i].Value);
                        }
                    }
					for (int i=0;i<4;i++)
					{
                        if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 6 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 6 + i].Value = 0;
                            if (sheet.Cells[60, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 6 + i].Value = 0;
                            if (sheet.Cells[66, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 6 + i].Value = 0;
                            if (sheet.Cells[72, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 6 + i].Value = 0;
                            sheet.Cells[68, 6 + i].Value = Convert.ToInt32(sheet.Cells[54, 6 + i].Value) + Convert.ToInt32(sheet.Cells[60, 6 + i].Value) + Convert.ToInt32(sheet.Cells[66, 6 + i].Value) + Convert.ToInt32(sheet.Cells[72, 6 + i].Value);
                        }
						
					}
				}
				if (FiscalQuarter == 4)
				{
					for (int i=0;i<2;i++)
					{
                        if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 3 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 3 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 3 + i].Value = 0;
                            if (sheet.Cells[60, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 3 + i].Value = 0;
                            if (sheet.Cells[66, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 3 + i].Value = 0;
                            if (sheet.Cells[72, 3 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 3 + i].Value = 0;

                            sheet.Cells[74, 3 + i].Value = Convert.ToInt32(sheet.Cells[54, 3 + i].Value) + Convert.ToInt32(sheet.Cells[60, 3 + i].Value) + Convert.ToInt32(sheet.Cells[66, 3 + i].Value) + Convert.ToInt32(sheet.Cells[72, 3 + i].Value);
                        }
					}
					for (int i=0;i<4;i++)
					{
                        if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[60, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[66, 6 + i].Value.ToString().Trim().Length != 0 && sheet.Cells[72, 6 + i].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[54, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[54, 6 + i].Value = 0;
                            if (sheet.Cells[60, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[60, 6 + i].Value = 0;
                            if (sheet.Cells[66, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[66, 6 + i].Value = 0;
                            if (sheet.Cells[72, 6 + i].Value.ToString().Trim().Length == 0)
                                sheet.Cells[72, 6 + i].Value = 0;
                            sheet.Cells[74, 6 + i].Value = Convert.ToInt32(sheet.Cells[54, 6 + i].Value) + Convert.ToInt32(sheet.Cells[60, 6 + i].Value) + Convert.ToInt32(sheet.Cells[66, 6 + i].Value) + Convert.ToInt32(sheet.Cells[72, 6 + i].Value);
                        }
					}
				}  
					
				//3rd page
			
				//1st quarter
				if (FiscalQuarter == 1 || FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					sheet.Cells[90,3].Value = dataSR.Tables[0].Rows[0][15];
					sheet.Cells[91,3].Value = dataSR.Tables[0].Rows[1][15];
					sheet.Cells[92,3].Value = dataSR.Tables[0].Rows[2][15];
						
					sheet.Cells[94,3].Value = Convert.ToInt32(sheet.Cells[90,3].Value) + Convert.ToInt32(sheet.Cells[91,3].Value) + Convert.ToInt32(sheet.Cells[92,3].Value) ;
						
					for (int i=1;i<4;i++)
					{
						sheet.Cells[90,(i*2)+2].Value = dataSR.Tables[0].Rows[0][15+i];
						sheet.Cells[91,(i*2)+2].Value = dataSR.Tables[0].Rows[1][15+i];
						sheet.Cells[92,(i*2)+2].Value = dataSR.Tables[0].Rows[2][15+i];
						
						sheet.Cells[94,(i*2)+2].Value = Convert.ToInt32(sheet.Cells[90,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[91,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[92,(i*2)+2].Value) ;
					}
						
				}
				//2nd quarter
				if (FiscalQuarter == 2 || FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					sheet.Cells[96,3].Value = dataSR.Tables[0].Rows[3][15];
					sheet.Cells[97,3].Value = dataSR.Tables[0].Rows[4][15];
					sheet.Cells[98,3].Value = dataSR.Tables[0].Rows[5][15];
						
					sheet.Cells[100,3].Value = Convert.ToInt32(sheet.Cells[96,3].Value) + Convert.ToInt32(sheet.Cells[97,3].Value) + Convert.ToInt32(sheet.Cells[98,3].Value) ;
					for (int i=1;i<4;i++)
					{
						sheet.Cells[96,(i*2)+2].Value = dataSR.Tables[0].Rows[3][15+i];
						sheet.Cells[97,(i*2)+2].Value = dataSR.Tables[0].Rows[4][15+i];
						sheet.Cells[98,(i*2)+2].Value = dataSR.Tables[0].Rows[5][15+i];

						sheet.Cells[100,(i*2)+2].Value = Convert.ToInt32(sheet.Cells[96,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[97,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[98,(i*2)+2].Value) ;
					}
				}
				//3rd quarter
				if (FiscalQuarter == 3 || FiscalQuarter == 4)
				{
					sheet.Cells[102,3].Value = dataSR.Tables[0].Rows[6][15];
					sheet.Cells[103,3].Value = dataSR.Tables[0].Rows[7][15];
					sheet.Cells[104,3].Value = dataSR.Tables[0].Rows[8][15];
						
					sheet.Cells[106,3].Value = Convert.ToInt32(sheet.Cells[102,3].Value) + Convert.ToInt32(sheet.Cells[103,3].Value) + Convert.ToInt32(sheet.Cells[104,3].Value) ;
					for (int i=1;i<4;i++)
					{
						sheet.Cells[102,(i*2)+2].Value = dataSR.Tables[0].Rows[6][15+i];
						sheet.Cells[103,(i*2)+2].Value = dataSR.Tables[0].Rows[7][15+i];
						sheet.Cells[104,(i*2)+2].Value = dataSR.Tables[0].Rows[8][15+i];

						sheet.Cells[106,(i*2)+2].Value = Convert.ToInt32(sheet.Cells[102,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[103,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[104,(i*2)+2].Value) ;
					}
				}
				//4th quarter
				if (FiscalQuarter == 4)
				{
					sheet.Cells[108,3].Value = dataSR.Tables[0].Rows[9][15];
					sheet.Cells[109,3].Value = dataSR.Tables[0].Rows[10][15];
					sheet.Cells[110,3].Value = dataSR.Tables[0].Rows[11][15];
						
					sheet.Cells[112,3].Value = Convert.ToInt32(sheet.Cells[108,3].Value) + Convert.ToInt32(sheet.Cells[109,3].Value) + Convert.ToInt32(sheet.Cells[110,3].Value) ;
					for (int i=1;i<4;i++)
					{
						sheet.Cells[108,(i*2)+2].Value = dataSR.Tables[0].Rows[9][15+i];
						sheet.Cells[109,(i*2)+2].Value = dataSR.Tables[0].Rows[10][15+i];
						sheet.Cells[110,(i*2)+2].Value = dataSR.Tables[0].Rows[11][15+i];

						sheet.Cells[112,(i*2)+2].Value = Convert.ToInt32(sheet.Cells[108,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[109,(i*2)+2].Value) + Convert.ToInt32(sheet.Cells[110,(i*2)+2].Value) ;
					}
				}
				//YTD
				if (FiscalQuarter == 1)
				{
                    if (sheet.Cells[94, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[100, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[106, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[112, 3].Value.ToString().Trim().Length != 0)
                    {
                        if (sheet.Cells[94, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[94, 3].Value = 0;
                        if (sheet.Cells[100, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[100, 3].Value = 0;
                        if (sheet.Cells[106, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[106, 3].Value = 0;
                        if (sheet.Cells[112, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[112, 3].Value = 0;
                        sheet.Cells[96, 3].Value = Convert.ToInt32(sheet.Cells[94, 3].Value) + Convert.ToInt32(sheet.Cells[100, 3].Value) + Convert.ToInt32(sheet.Cells[106, 3].Value) + Convert.ToInt32(sheet.Cells[112, 3].Value);
                    }
					
					for (int i=1;i<4;i++)
					{
                        if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[94, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[100, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[106, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[112, (i * 2) + 2].Value = 0;
                            sheet.Cells[96, (i * 2) + 2].Value = Convert.ToInt32(sheet.Cells[94, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[100, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[106, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[112, (i * 2) + 2].Value);
                        }
					}
				}
				if (FiscalQuarter == 2)
				{
                    if (sheet.Cells[94, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[100, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[106, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[112, 3].Value.ToString().Trim().Length != 0)
                    {
                        if (sheet.Cells[94, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[94, 3].Value = 0;
                        if (sheet.Cells[100, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[100, 3].Value = 0;
                        if (sheet.Cells[106, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[106, 3].Value = 0;
                        if (sheet.Cells[112, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[112, 3].Value = 0;
                        sheet.Cells[102, 3].Value = Convert.ToInt32(sheet.Cells[94, 3].Value) + Convert.ToInt32(sheet.Cells[100, 3].Value) + Convert.ToInt32(sheet.Cells[106, 3].Value) + Convert.ToInt32(sheet.Cells[112, 3].Value);
                    }
					
					for (int i=1;i<4;i++)
					{
                        if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[94, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[100, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[106, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[112, (i * 2) + 2].Value = 0;
                            sheet.Cells[102, (i * 2) + 2].Value = Convert.ToInt32(sheet.Cells[94, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[100, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[106, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[112, (i * 2) + 2].Value);
                        }
					}
				}
				if (FiscalQuarter == 3)
				{
                    if (sheet.Cells[94, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[100, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[106, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[112, 3].Value.ToString().Trim().Length != 0)
                    {
                        if (sheet.Cells[94, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[94, 3].Value = 0;
                        if (sheet.Cells[100, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[100, 3].Value = 0;
                        if (sheet.Cells[106, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[106, 3].Value = 0;
                        if (sheet.Cells[112, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[112, 3].Value = 0;
                        sheet.Cells[108, 3].Value = Convert.ToInt32(sheet.Cells[94, 3].Value) + Convert.ToInt32(sheet.Cells[100, 3].Value) + Convert.ToInt32(sheet.Cells[106, 3].Value) + Convert.ToInt32(sheet.Cells[112, 3].Value);
                    }
					
					for (int i=1;i<4;i++)
					{
                        if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[94, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[100, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[106, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[112, (i * 2) + 2].Value = 0;
                            sheet.Cells[108, (i * 2) + 2].Value = Convert.ToInt32(sheet.Cells[94, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[100, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[106, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[112, (i * 2) + 2].Value);
                        }
					}
				}
				if (FiscalQuarter == 4)
				{
                    if (sheet.Cells[94, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[100, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[106, 3].Value.ToString().Trim().Length != 0 && sheet.Cells[112, 3].Value.ToString().Trim().Length != 0)
                    {
                        if (sheet.Cells[94, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[94, 3].Value = 0;
                        if (sheet.Cells[100, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[100, 3].Value = 0;
                        if (sheet.Cells[106, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[106, 3].Value = 0;
                        if (sheet.Cells[112, 3].Value.ToString().Trim().Length == 0)
                            sheet.Cells[112, 3].Value = 0;
                        sheet.Cells[114, 3].Value = Convert.ToInt32(sheet.Cells[94, 3].Value) + Convert.ToInt32(sheet.Cells[100, 3].Value) + Convert.ToInt32(sheet.Cells[106, 3].Value) + Convert.ToInt32(sheet.Cells[112, 3].Value);
                    }
					
					for (int i=1;i<4;i++)
					{
                        if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length != 0 && sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length != 0)
                        {
                            if (sheet.Cells[94, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[94, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[100, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[100, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[106, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[106, (i * 2) + 2].Value = 0;
                            if (sheet.Cells[112, (i * 2) + 2].Value.ToString().Trim().Length == 0)
                                sheet.Cells[112, (i * 2) + 2].Value = 0;
                            sheet.Cells[114, (i * 2) + 2].Value = Convert.ToInt32(sheet.Cells[94, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[100, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[106, (i * 2) + 2].Value) + Convert.ToInt32(sheet.Cells[112, (i * 2) + 2].Value);
                        }
					}
				}  
			
							
				//For page 4:
				if (FiscalQuarter == 4)
				{
                    //sheet.Cells[121,1].Value = "FSPA010-R1";
                    sheet.Cells[121, 1].Value = "SNAP-R9 - Analysis Data";
                    sheet.Cells[123,1].Value = Region;
					sheet.Cells[124,1].Value = State;
					if (sqlLocation.IndexOf("Region") >= 0)
						sheet.Cells[124,1].Value = "Regional Total";
					if (sqlLocation == "")
					{
						sheet.Cells[122,1].Value = "";
						sheet.Cells[123,1].Value = "National Total";}
//					sheet.Cells[125,1].Value = "FOOD STAMP OPERATIONAL";
					sheet.Cells[125,1].Value = "Program: SNAP-OP";
//					sheet.Cells[121,4].Value = "NATIONAL DATA BANK VERSION 8.1 - FOOD STAMP PROGRAM";
					sheet.Cells[121,3].Value = "NATIONAL DATA BANK VERSION 8.1 - SUPPLEMENTAL NUTRITION ASSISTANCE PROGRAM";
					sheet.Cells[122,4].Value = "     EMPLOYMENT AND TRAINING (E/T) REPORT FNS - 583";
					sheet.Cells[123,4].Value = "CATEGORICAL/INDIVIDUAL EXEMPTIONS AND COMPONENTS";
					sheet.Cells[124,4].Value = FYHeader;
					sheet.Cells[121,8].Value = "DATE:";
					sheet.Cells[122,8].Value = "TIME:";
					sheet.Cells[121,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[122,9].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
					sheet.Cells[128,1].Value = "CODE";
					sheet.Cells[128,2].Value = "CATEGORICAL EXEMPTIONS (9)";
					sheet.Cells[128,4].Value = "NUMBER";
					sheet.Cells[128,6].Value = "CODE";
					sheet.Cells[128,7].Value = "PARTICIPANT COMPONENTS (10)";
					sheet.Cells[128,9].Value = "NUMBER";

					//Getting the Border color for the title: 
					for (int col=1; col<=9; col++)
					{
						sheet.Cells[128,col].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
						sheet.Cells[128,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgMedium);
						sheet.Cells[128,col].Format.set_BorderColor(SACellBorderIndex.sabpAll,12632256);
						sheet.Cells[128,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgMedium);
					}
					int rowcount = dspage4.Tables[0].Rows.Count;
					//Data part
					for(int j=130;j<149;j++)
					{
						sheet.Cells[j,6].Value = "";
						sheet.Cells[j,7].Value = "";
						sheet.Cells[j,8].Value = "";
						sheet.Cells[j,9].Value = "";
					}

					for (int i=0;i<dspage4.Tables[0].Rows.Count;i++)
					{
						sheet.Cells[130+i,6].Value = dspage4.Tables[0].Rows[i][0];
						sheet.Cells[130+i,7].Value = dspage4.Tables[0].Rows[i][1];
						sheet.Cells[130+i,9].Value = dspage4.Tables[0].Rows[i][2];
						Componenttotal += Convert.ToInt32(dspage4.Tables[0].Rows[i][2]);
						sheet.Cells[130+i,7].Value = 
							(Convert.ToString(sheet.Cells[130+i,6].Value) == "OT")? sheet.Cells[130+i,7].Value = "Other Participant Components":sheet.Cells[130+i,7].Value;

					}
				
                
				
					//This is to avoid. For region and State, the data in 4th page should not pass from state page to region page.
										
					sheet.Cells[130+rowcount,6].Value = "";
					sheet.Cells[130+rowcount+1,6].Value = "";
					sheet.Cells[130+rowcount+2,6].Value = "";
					sheet.Cells[130+rowcount+3,6].Value = "";
					sheet.Cells[130+rowcount+4,6].Value = "TOTAL PARTICIPANT COMPONENTS";

					sheet.Cells[130+rowcount,7].Value = "";
					sheet.Cells[130+rowcount+1,7].Value = "";
					sheet.Cells[130+rowcount+2,7].Value = "";
					sheet.Cells[130+rowcount+3,7].Value = "";
					sheet.Cells[130+rowcount+4,7].Value = "";

					sheet.Cells[130+rowcount,9].Value = "";
					sheet.Cells[130+rowcount+1,9].Value = "";
					sheet.Cells[130+rowcount+2,9].Value = "";
					sheet.Cells[130+rowcount+3,9].Value = "";
					sheet.Cells[130+rowcount+4,9].Value = Componenttotal;
					Componenttotal = 0;

					for(int i=5;i<12;i++)
					{
						sheet.Cells[130+rowcount+i,i].Value = "";	
					}
				
			//1)Data part for Categorical Exemptions:
			//First need to clear the place to show the data not to overlap between sheets.
				
					for(int j=130;j<175;j++)
					{
						sheet.Cells[j,1].Value = "";
						sheet.Cells[j,2].Value = "";
						sheet.Cells[j,3].Value = "";
						sheet.Cells[j,4].Value = "";
					}
					for (int i=0;i<dspage4CE.Tables[0].Rows.Count;i++)
					{
						sheet.Cells[130+i,1].Value = dspage4CE.Tables[0].Rows[i][0];
						sheet.Cells[130+i,2].Value = dspage4CE.Tables[0].Rows[i][1];
						sheet.Cells[130+i,4].Value = dspage4CE.Tables[0].Rows[i][2];
						CatExempttotal += Convert.ToInt32(dspage4CE.Tables[0].Rows[i][2]);
						sheet.Cells[130+i,2].Value = 
							(Convert.ToString(sheet.Cells[130+i,1].Value) == "OT")? sheet.Cells[130+i,2].Value = "Other Categorical Exemptions":sheet.Cells[130+i,2].Value;
											
						sheet.Cells[130+rowcountCE+4,1].Value = "";
						sheet.Cells[130+rowcountCE+4,2].Value = "";
						sheet.Cells[130+rowcountCE+4,3].Value = "";
						sheet.Cells[130+rowcountCE+4,4].Value = "";
						sheet.Cells[130+rowcountCE+5,1].Value = "TOTAL CATEGORICAL EXEMPTIONS";
						sheet.Cells[130+rowcountCE+5,2].Value = "";
						sheet.Cells[130+rowcountCE+5,3].Value = "";
						sheet.Cells[130+rowcountCE+5,4].Value = CatExempttotal;
					}
					sheet.Cells[130+rowcountCE+7,1].Value = "CODE";
					sheet.Cells[130+rowcountCE+7,2].Value = "INDIVIDUAL EXEMPTIONS (11)";
					sheet.Cells[130+rowcountCE+7,3].Value = "";
					sheet.Cells[130+rowcountCE+7,4].Value = "NUMBER";
					//Individual Exemptions
					//to have the previous line as empty:
					sheet.Cells[130+rowcountCE+6,1].Value = "";
					sheet.Cells[130+rowcountCE+6,2].Value = "";
					sheet.Cells[130+rowcountCE+6,3].Value = "";
					sheet.Cells[130+rowcountCE+6,4].Value = "";
					//Only line "code, Ind Exem, Number" should show bold. Others should not  show bold.
					for (int j=4;j<7;j++)
					{
						sheet.Cells[130+rowcountCE+j,1].Format.Font.Bold = 0;
						sheet.Cells[130+rowcountCE+j,2].Format.Font.Bold = 0;
						sheet.Cells[130+rowcountCE+j,3].Format.Font.Bold = 0;
						sheet.Cells[130+rowcountCE+j,4].Format.Font.Bold = 0;}
					for (int j=8;j<15;j++)
					{
						sheet.Cells[130+rowcountCE+j,1].Format.Font.Bold = 0;
						sheet.Cells[130+rowcountCE+j,2].Format.Font.Bold = 0;
						sheet.Cells[130+rowcountCE+j,3].Format.Font.Bold = 0;
						sheet.Cells[130+rowcountCE+j,4].Format.Font.Bold = 0;}
					//to have the next line as empty:
					sheet.Cells[130+rowcountCE+8,1].Value = "";
					sheet.Cells[130+rowcountCE+8,2].Value = "";
					sheet.Cells[130+rowcountCE+8,3].Value = "";
					sheet.Cells[130+rowcountCE+8,4].Value = "";
					//bold
					sheet.Cells[130+rowcountCE+7,1].Format.Font.Bold = 1;
					sheet.Cells[130+rowcountCE+7,2].Format.Font.Bold = 1;
					sheet.Cells[130+rowcountCE+7,4].Format.Font.Bold = 1;
							

			for (int i=0;i<dspage4OE.Tables[0].Rows.Count;i++)
					{
						sheet.Cells[130+rowcountCE+9+i,1].Value = dspage4OE.Tables[0].Rows[i][0];
						sheet.Cells[130+rowcountCE+9+i,2].Value = dspage4OE.Tables[0].Rows[i][1];
						sheet.Cells[130+rowcountCE+9+i,4].Value = dspage4OE.Tables[0].Rows[i][2];
						IndvlExempttotal += Convert.ToInt32(dspage4OE.Tables[0].Rows[i][2]);
						sheet.Cells[130+rowcountCE+9+i,2].Value = 
							(Convert.ToString(sheet.Cells[130+rowcountCE+9+i,1].Value) == "OT")? sheet.Cells[130+rowcountCE+9+i,2].Value = "Other Individual Exemptions":sheet.Cells[130+rowcountCE+9+i,2].Value;
						
						sheet.Cells[130+rowcountCE+9+rowcountOE,1].Value = "";
						sheet.Cells[130+rowcountCE+9+rowcountOE,2].Value = "";
						sheet.Cells[130+rowcountCE+9+rowcountOE,4].Value = "";
						sheet.Cells[130+rowcountCE+10+rowcountOE,1].Value="TOTAL INDIVIDUAL EXEMPTIONS";
						sheet.Cells[130+rowcountCE+10+rowcountOE,2].Value="";
						sheet.Cells[130+rowcountCE+10+rowcountOE,4].Value=IndvlExempttotal;
						sheet.Cells[130+rowcountCE+11+rowcountOE,1].Value="";
						sheet.Cells[130+rowcountCE+11+rowcountOE,2].Value="";
						sheet.Cells[130+rowcountCE+11+rowcountOE,4].Value="";
					}
					sheet.Cells[130+rowcountCE+12+rowcountOE,1].Value="GRAND TOTAL : ALL EXEMPTIONS";
					sheet.Cells[130+rowcountCE+12+rowcountOE,2].Value = "";
					sheet.Cells[130+rowcountCE+12+rowcountOE,4].Value=CatExempttotal + IndvlExempttotal;
					CatExempttotal = 0; IndvlExempttotal = 0;//reset
					if (FiscalYear < 1999)
					{
						sheet.Cells[130+rowcountCE+13+rowcountOE,1].Value="";
						sheet.Cells[130+rowcountCE+13+rowcountOE,2].Value="";
						sheet.Cells[130+rowcountCE+13+rowcountOE,3].Value="";
						sheet.Cells[130+rowcountCE+13+rowcountOE,4].Value="";
						sheet.Cells[130+rowcountCE+14+rowcountOE,1].Value="NOTE: Fiscal year information reported on the 4th quarter FNS - 583 report";
						sheet.Cells[130+rowcountCE+15+rowcountOE,1].Value=Note2;
						sheet.Cells[130+rowcountCE+14+rowcountOE,2].Value="";
						sheet.Cells[130+rowcountCE+14+rowcountOE,3].Value="";
						sheet.Cells[130+rowcountCE+14+rowcountOE,4].Value="";
						sheet.Cells[130+rowcountCE+15+rowcountOE,2].Value="";
						sheet.Cells[130+rowcountCE+15+rowcountOE,3].Value="";
						sheet.Cells[130+rowcountCE+15+rowcountOE,4].Value="";
						for (int j=16;j<30;j++)
						{
							sheet.Cells[130+rowcountCE+j+rowcountOE,1].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,2].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,3].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,4].Value="";
						}
					}
					else //for showing Note on bottom of page for years after 1998.
					{
						for (int j=13;j<24;j++)
						{
							sheet.Cells[130+rowcountCE+j+rowcountOE,1].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,2].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,3].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,4].Value="";
						}
						sheet.Cells[130+rowcountCE+24+rowcountOE,1].Value = "NOTE: Fiscal year information reported on the 4th quarter FNS - 583 report";
						sheet.Cells[130+rowcountCE+25+rowcountOE,1].Value = Note2;
						sheet.Cells[130+rowcountCE+24+rowcountOE,2].Value = "";
						sheet.Cells[130+rowcountCE+24+rowcountOE,3].Value = "";
						sheet.Cells[130+rowcountCE+24+rowcountOE,4].Value = "";
						sheet.Cells[130+rowcountCE+25+rowcountOE,2].Value = "";
						sheet.Cells[130+rowcountCE+25+rowcountOE,3].Value = "";
						sheet.Cells[130+rowcountCE+25+rowcountOE,4].Value = "";
						for (int j=26;j<30;j++)
						{
							sheet.Cells[130+rowcountCE+j+rowcountOE,1].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,2].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,3].Value="";
							sheet.Cells[130+rowcountCE+j+rowcountOE,4].Value="";
						}
					}
					
					for (int row = 130;row <= 200;row++)
					{
						for (int col = 1;col<=9;col++)
						{
							sheet.Cells[row,col].Format.Number = "#,##0;-$#,##0";
						}
					}
					for (int row = 121;row <= 128;row++)
					{
						for (int col = 1;col<=9;col++)
						{
							sheet.Cells[row,col].Format.Font.Bold = 1;
						}
					}
					sheet.Cells[121,9].Format.Font.Bold = 0;
					sheet.Cells[122,9].Format.Font.Bold = 0;
                   
			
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
			
			if (FiscalQuarter == 4)
			{
				sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,170,9); //changed from 160 to 170
			   
			}
			else 
			{
				sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,120,9); 
				sheet.Cells[121,1].Value = "";
					
			}
			
			sheet.ShowGridlines = 0;
			//SetFooter(sheet);
			return sheet; 
		}

		public void SetFooter(SAWorksheet sheet)
		{
            //sheet.PageSetup.HeaderMargin = 0.25;
            //sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized for Release.";
            //sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
            //sheet.PageSetup.CenterFooter = "&8Page &P of &N";
            sheet.PageSetup.LeftFooter = "&6Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
            sheet.PageSetup.CenterFooter = "&6Page &P of &N";
            sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Release.";
		}
				
		protected override void GetTimeList() 
		{		
		}

		protected override void GetLocationList() 
		{		
		}
	}
}
