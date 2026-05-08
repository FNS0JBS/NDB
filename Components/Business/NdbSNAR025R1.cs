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

	public class NdbSNAR025R1 : NdbReport 
	{
		string errorString = "There is no data for the selected criteria.";
		int reportYear, PreviousYear, reportYearActual;	
		protected string[] timeArray;
		string CYMonthStart, CYMonthEnd, CYMonthStartPrev, CYMonthEndPrev;			
		private string sqlTime, sqlLocation, sqlLocation90d,agencyId, sqlTimePrev;		
		int worksheetCount;			
		SAWorksheet sheet;
		private int countnew;
		private string RegionId;
		
		
		DataSet dataSR6,dataSR6Prev;
		const int SQL_INDV_SA_RO = 0;
		const int SQL_STATE_TOTAL = 1;
		const int SQL_INDV_RO = 2;
		const int SQL_INDV_US = 5;
		
		ArrayList SAArray = new ArrayList();
		
							
		
		public NdbSNAR025R1() 
		{
			this.ReportName = "SNAR025R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			string sql,Region, State, WorksheetName,StateId,Statename,sql1;
			int timeStrYear;
			
			string ElementList = "9002,9003,9004,9005,9006,9007,9008," + 
				                 "9009,9010,9011,9012,9013,9014,9015,9016,9017,9018,9019,9020,9021,9022, " + 
				                 "9023,9024,9025,9026,9027,9028,9029,9030,9031";
			
																 
			/*for(int i=0;i<ElementList.Length;i++)
				Elements += ElementList[i] + ",";				
			
			Elements.TrimEnd(',');*/

			sql = "SELECT RegionId, Name, Shortname from TRegion where regionid <> -1";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));	
			
				
			reportYear = timeStrYear;
			PreviousYear = reportYear - 1;
			reportYearActual = timeStrYear;

			CYMonthStart = (reportYear-1) + "10";
			CYMonthEnd = reportYear + "09";
            
			CYMonthStartPrev = (PreviousYear-1) + "10";
			CYMonthEndPrev = PreviousYear + "09";			    
				
						
			
			FYHeader = "APRIL " + reportYear.ToString() + " VS. " + "APRIL " + PreviousYear.ToString();
			
			sqlTime = "FiscalYear = " + reportYear + " and cymonth between " + CYMonthStart + " and " + CYMonthEnd;
			sqlTimePrev = "FiscalYear = " + PreviousYear + " and cymonth between " + CYMonthStartPrev + " and " + CYMonthEndPrev;

			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR025R1.xlsx", false);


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
						//WorksheetName = WorksheetName;
						string sqlstate = GetAgencyId(reportYear,sqlTime,sqlLocation);
						DataSet drAP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlTime,sqlLocation));
						countnew = drAP.Tables[0].Rows.Count;
						//   while (drAP.Read()) 
						for (int k=0;k<countnew;k++)
						{
							//need to include here
							agencyId = drAP.Tables[0].Rows[k]["AgencyId"].ToString();
							SAArray.Add(agencyId);
							//WorksheetName = WorksheetName + "("+agencyId+")";
							State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
							sqlLocation = " AgencyId = '" + agencyId + "' and ";
							sqlLocation90d = " AgencyId = " + agencyId + " and ";
							State = State + " " + agencyId;
							BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								StateId,sqlLocation90d,countnew,SQL_INDV_SA_RO,RegionId,ElementList);
						}	
						if (countnew > 1)
						{
							//WorksheetName += " Total";
							sqlLocation = " StateId = " + dsState1.Tables[0].Rows[j][0].ToString() + " and ";
							State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
							BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
								StateId,sqlLocation90d,countnew,SQL_STATE_TOTAL,RegionId,ElementList);
						}	
					}
					//
					//	Region Total
					//
					
					sqlLocation = " RegionId = " + RegionId + " and " ;
					sqlLocation90d = " RegionId = " + RegionId + " and ";					  
					//RegionShortname = GetRegionShortName(dtRegion, locationStr);
					WorksheetName = RegionShortname;
					State = "";StateId = "";
					//Region = Region;
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation90d,countnew,SQL_INDV_RO,RegionId,ElementList);
									
				}
				//
				//
				// US Total
				//
				sqlLocation = "";
				sqlLocation90d = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation90d,countnew,SQL_INDV_US,RegionId,ElementList);
				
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
					string sqlstate = GetAgencyId(reportYear,sqlTime,sqlLocation);
					DataSet drAP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlTime,sqlLocation));
					countnew = drAP.Tables[0].Rows.Count;
					//   while (drAP.Read()) 
					for (int i=0;i<countnew;i++)
					{
						agencyId = drAP.Tables[0].Rows[i]["AgencyId"].ToString();
						SAArray.Add(agencyId);
						//WorksheetName = WorksheetName + "("+agencyId+")";
						State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
						sqlLocation = " AgencyId = '" + agencyId + "' and ";
						sqlLocation90d = " AgencyId = " + agencyId + " and ";
						State = State + " " + agencyId;
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
							StateId,sqlLocation90d,countnew,SQL_INDV_SA_RO,RegionId, ElementList);
					}	
					if (countnew > 1)
					{
						//WorksheetName += " Total";
						sqlLocation = " StateId = " + drState[0].ToString() + " and ";
						State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  Statename:"State : " + "SA --- " +  Statename;						   
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
							StateId,sqlLocation90d,countnew,SQL_STATE_TOTAL,RegionId, ElementList);
					}										
				}
				//
				//  Region Total
				//
					
				sqlLocation = " RegionId = " + RegionId + " and ";
				sqlLocation90d = " RegionId = " + RegionId + " and ";					  
				string RegionShortname = GetRegionShortName(dtRegion, locationStr);
				WorksheetName = RegionShortname;
				State = "";StateId = "";
				//Region = Region;
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation90d,countnew,SQL_INDV_RO,RegionId, ElementList);
				
				//
				//
				// US Total
				//
					
				sqlLocation = "";
				sqlLocation90d = "" ;
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation90d,countnew,SQL_INDV_US,RegionId, ElementList);				
					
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
				string sqlstate = GetAgencyId(reportYear,sqlTime,sqlLocation);
				DataSet drAP = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAgencyId(reportYear,sqlTime,sqlLocation));
				countnew = drAP.Tables[0].Rows.Count;
				//   while (drAP.Read()) 
				for (int i=0;i<countnew;i++)
				{
					agencyId = drAP.Tables[0].Rows[i]["AgencyId"].ToString();
					SAArray.Add(agencyId);
					// WorksheetName = WorksheetName + "("+agencyId+")";
					State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  dsState.Tables[0].Rows[0][3].ToString():"State : " + "SA --- " +  dsState.Tables[0].Rows[0][3].ToString();						   
					sqlLocation = " AgencyId = '" + agencyId + "' and ";
					sqlLocation90d = " AgencyId = " + agencyId + " and ";
					State = State + " " + agencyId;
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation90d,countnew,SQL_INDV_SA_RO,RegionId, ElementList);
				}
				if (countnew > 1)
				{
					sqlLocation = " StateId = " + locationStr + " and ";
					// WorksheetName += " Total";
					State = (agencyId.Substring(2,3) == "943")? "State : " + "RO --- " +  dsState.Tables[0].Rows[0][3].ToString():"State : " + "SA --- " +  dsState.Tables[0].Rows[0][3].ToString();						   
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
						StateId,sqlLocation90d,countnew,SQL_STATE_TOTAL,RegionId, ElementList);
				}

				//
				//	Region Total
				//
				
				sqlLocation = " RegionId = " + RegionId + " and " ;
				sqlLocation90d = " RegionId = " + RegionId + " and ";					  
				WorksheetName = RegionShortname;
				State = "";StateId = "";
				//Region = Region ;
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation90d,countnew,SQL_INDV_RO,RegionId, ElementList);
					   
				
				//
				// US Total
				//
					
				

				sqlLocation = "" ;
				sqlLocation90d = "" ;
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation90d,countnew,SQL_INDV_US,RegionId, ElementList);
			}
			else 
			{	//
				// US Total
				//
				
				sqlLocation = "" ;
				sqlLocation90d = "" ;
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, reportYear, agencyId, 
					StateId,sqlLocation90d,countnew,SQL_INDV_US,RegionId, ElementList);
			}
			       
		
			if (worksheetCount == 0)
			{
				sheet= xlApp.Worksheets[1];
				sheet.Cells.MergeCells(6,1,1,3);
				sheet.Cells[6,1].Value = errorString;
				sheet.Cells[6,1].Format.Font.Bold = 2;
				sheet.Cells[6,1].Format.Font.Color = 255;
				            				
				sheet.Cells[4,3].Value = FYHeader;
				sheet.Cells[1,5].Value = "Date: "+DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,5].Value = "Time: " +DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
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
			StringBuilder sqlAgency = new StringBuilder(@"select distinct Rtrim(Agencyid) AgencyId from s1.dbo.TMeasure009   
                                                    where  $sqlTime$ $sqlLocation$ ");
			sqlAgency=sqlAgency.Replace("$reportYear$",reportYear.ToString());
			sqlAgency=sqlAgency.Replace("$sqlTime$",sqlTime);
			sqlAgency=sqlAgency.Replace("$sqlLocation$",sqlLocation);
			return sqlAgency.ToString();
		}

		private string GetData1(int reportYear,string sqlTime,string sqlLocation,string ElementList)
		{
			StringBuilder sqlData = new StringBuilder(@"
select T1.elementid,IsNull(T2.Cellvalue,0) Cellvalue from 
(select elementid from TElement where elementid in 
($ElementList$)) T1
left join 
(
select Elementid,isnull(sum(cellvalue),0) Cellvalue from s1.dbo.TMeasure009 
where elementid in ($ElementList$) and programid = 'CSFP' and $sqlLocation$  $sqlTime$ 
group by elementid ) T2
on T1.elementid = T2.Elementid 
order by T1.elementid");

			sqlData = sqlData.Replace("$ElementList$",ElementList);
			sqlData = sqlData.Replace("$sqlTime$",sqlTime);
			sqlData = sqlData.Replace("$sqlLocation$",sqlLocation);
			return sqlData.ToString();
		}

		private string GetDataPrev(int PreviousYear,string sqlTimePrev,string sqlLocation,string ElementList)
		{
			StringBuilder sqlData = new StringBuilder(@"
select T1.elementid,IsNull(T2.Cellvalue,0) Cellvalue from 
(select elementid from TElement where elementid in 
($ElementList$)) T1
left join 
(
select Elementid,isnull(sum(cellvalue),0) Cellvalue from s1.dbo.TMeasure009 
where elementid in ($ElementList$) and programid = 'CSFP' and $sqlLocation$  $sqlTime$ 
group by elementid ) T2
on T1.elementid = T2.Elementid 
order by T1.elementid");

			sqlData = sqlData.Replace("$ElementList$",ElementList);
			sqlData = sqlData.Replace("$sqlTime$",sqlTimePrev);
			sqlData = sqlData.Replace("$sqlLocation$",sqlLocation);
			return sqlData.ToString();
		}


  private void BindData(string sqlTime, string sqlLocation, string WorksheetName, 
			string FYHeader, string Region, string State, int reportYear, string agencyid, 
			string StateId,string sqlLocation90d,int countnew,int sqlType,string RegionId, string ElementList)
		{
	
			switch(sqlType)
			{
				case SQL_INDV_SA_RO:
					
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData1(reportYear,sqlTime,sqlLocation,ElementList));
					dataSR6Prev = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDataPrev(PreviousYear, sqlTimePrev, sqlLocation, ElementList));
					break;
				case SQL_STATE_TOTAL:
					
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData1(reportYear,sqlTime,sqlLocation,ElementList));
					dataSR6Prev = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDataPrev(PreviousYear, sqlTimePrev, sqlLocation, ElementList));
					break;
				case SQL_INDV_RO:
					
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData1(reportYear,sqlTime,sqlLocation,ElementList));
					dataSR6Prev = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDataPrev(PreviousYear, sqlTimePrev, sqlLocation, ElementList));
					break;
				
				case SQL_INDV_US:
					
					dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetData1(reportYear,sqlTime,sqlLocation,ElementList));
					dataSR6Prev = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDataPrev(PreviousYear, sqlTimePrev, sqlLocation, ElementList));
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
			sheet.Cells[4,1].Value = State;

			sheet.Cells[4,3].Value = FYHeader;
			sheet.Cells[1,5].Value = "Date: "+DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			sheet.Cells[2,5].Value = "Time: " +DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");	
		
			sheet.Cells[7,2].Value = "APRIL "; 
			sheet.Cells[7,3].Value = "APRIL "; 
			sheet.Cells[8,2].Value = reportYear.ToString();
			sheet.Cells[8,3].Value = PreviousYear.ToString();

							
			for (int i=0;i<5;i++)
			{				
				sheet.Cells[i+10,2].Value = dataSR6.Tables[0].Rows[i]["Cellvalue"];	
				sheet.Cells[i+10,3].Value = dataSR6Prev.Tables[0].Rows[i]["Cellvalue"];											
			}	
			for (int i=5;i<10;i++)
			{
                sheet.Cells[i+11,2].Value = dataSR6.Tables[0].Rows[i]["Cellvalue"];
			    sheet.Cells[i+11,3].Value = dataSR6Prev.Tables[0].Rows[i]["Cellvalue"];	
			}
			for (int i=10;i<15;i++)
			{
				sheet.Cells[i+12,2].Value = dataSR6.Tables[0].Rows[i]["Cellvalue"];
				sheet.Cells[i+12,3].Value = dataSR6Prev.Tables[0].Rows[i]["Cellvalue"];	
			}
			for (int i=15;i<20;i++)
			{
				sheet.Cells[i+13,2].Value = dataSR6.Tables[0].Rows[i]["Cellvalue"];
				sheet.Cells[i+13,3].Value = dataSR6Prev.Tables[0].Rows[i]["Cellvalue"];	
			}
			for (int i=20;i<25;i++)
			{
				sheet.Cells[i+14,2].Value = dataSR6.Tables[0].Rows[i]["Cellvalue"];
				sheet.Cells[i+14,3].Value = dataSR6Prev.Tables[0].Rows[i]["Cellvalue"];	
			}
			for (int i=25;i<30;i++)
			{
				sheet.Cells[i+15,2].Value = dataSR6.Tables[0].Rows[i]["Cellvalue"];
				sheet.Cells[i+15,3].Value = dataSR6Prev.Tables[0].Rows[i]["Cellvalue"];	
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
			
			sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,44,6);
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
