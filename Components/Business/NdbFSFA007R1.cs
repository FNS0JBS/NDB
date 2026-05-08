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

	public class NdbFSFA007R1 : NdbReport 
	{
		string errorString = "There is no data for the selected criteria.";
	
		protected string[] timeArray;
		string CYMonthStart, CYMonthEnd;
			
		private string sqlTime, sqlLocation;
		private string Firstquarter,Secondquarter,Thirdquarter,Fourthquarter;
		int worksheetCount,count;
		new int FiscalYear;
				
		SAWorksheet sheet;
		decimal one1,one2,one3,one4,one5,one6,one7,one8,one9,one10,one11,one12,one13,one14,one15,one16;
        decimal one17,one18,one19,one20,one21,one22,one23,one24;
		DataSet dataPD;
				
		
		public NdbFSFA007R1() 
		{
			this.ReportName = "FSFA007R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			string sql,sql1, Region, State, WorksheetName,LOC,StateId,Statename;
			

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			FiscalYear = Convert.ToInt32(timeStr.Substring(0,4));
			
			if (timeStr.Length == 4)
			{
				CYMonthStart = (FiscalYear-1) + "10";
				CYMonthEnd = FiscalYear.ToString() + "09";
				
				FYHeader = "FISCAL YEAR " + FiscalYear.ToString();
			}
			
			sqlTime = "FiscalYear = " + FiscalYear;
			
			Firstquarter = FiscalYear-1 + "12";
			Secondquarter = FiscalYear + "03";
			Thirdquarter = FiscalYear + "06";
			Fourthquarter = FiscalYear + "09";
			

			//For showing the dataset in Excel sheet:
			count = 4;
			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSFA007R1.xlsx", false);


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
						if (State != "")
							//string StateId = sqlLocation.Substring(sqlLocation.Length-2);
							LOC = GetLetterOfCredit(StateId);
						else
							LOC = "";
						BindDataPD(Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, LOC,count,CYMonthEnd,FiscalYear,
							Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
						
					}
					//
					//	Region Total
					//
						
					sqlLocation = "RegionId = " + RegionId;
					WorksheetName = RegionShortname;
					State = "";StateId = "";
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, "",count,CYMonthEnd,FiscalYear,
						Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
					if (worksheetCount != 0)
					{
						for(int row=203; row<209; row++)
						{
							for(int col=4; col<=8; col++)
							{
								sheet.Cells[row,col].ClearContents();
							}
						}
					}
					
				}
				//
				// US Total
				//
				
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, "",count,CYMonthEnd,FiscalYear,
					Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				if (worksheetCount != 0)
				{
					for(int row=203; row<209; row++)
					{
						for(int col=4; col<=8; col++)
						{
							sheet.Cells[row,col].ClearContents();
						}
					}
				}
			
								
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
					if (State != "")
					{
						//string StateId = sqlLocation.Substring(sqlLocation.Length-2);
						LOC = GetLetterOfCredit(StateId);
					}
					else
						LOC = "";
					BindDataPD(Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, LOC,count,CYMonthEnd,FiscalYear,
						Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
					
				}
				//
				//  Region Total
				//
					
				sqlLocation = "RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dtRegion, locationStr);
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, "",count,CYMonthEnd,FiscalYear,
					Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				if (worksheetCount != 0)
				{
					for(int row=203; row<209; row++)
					{
						for(int col=4; col<=8; col++)
						{
							sheet.Cells[row,col].ClearContents();
						}
					}
				}
			
				//
				// US Total
				//
					
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, "",count,CYMonthEnd,FiscalYear,
					Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				if (worksheetCount != 0)
				{
					for(int row=203; row<209; row++)
					{
						for(int col=4; col<=8; col++)
						{
							sheet.Cells[row,col].ClearContents();
						}
					}
				}
								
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
				if (State != "")
					//string StateId = sqlLocation.Substring(sqlLocation.Length-2);
					LOC = GetLetterOfCredit(StateId);
				else
					LOC = "";
					BindDataPD(Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, 
					LOC,count,CYMonthEnd,FiscalYear,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				
	
				//
				//	Region Total
				//
				
				sqlLocation = "RegionId = " + RegionId;
				WorksheetName = RegionShortname;
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, "",count,
					CYMonthEnd,FiscalYear,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				if (worksheetCount != 0)
				{
					for(int row=203; row<209; row++)
					{
						for(int col=4; col<=8; col++)
						{
							sheet.Cells[row,col].ClearContents();
						}
					}
				}

				//
				// US Total
				//
					
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, "",count,
					CYMonthEnd,FiscalYear,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				if (worksheetCount != 0)
				{
					for(int row=203; row<209; row++)
					{
						for(int col=4; col<=8; col++)
						{
							sheet.Cells[row,col].ClearContents();
						}
					}
				}
				
			}
			else
			{			
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";StateId = "";
				//BindDataPD(Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, "",count,CYMonthEnd,FiscalYear,
					Firstquarter,Secondquarter,Thirdquarter,Fourthquarter,StateId);
			}
             
		
			if (worksheetCount == 0)
			{
				sheet= xlApp.Worksheets[1];
				sheet.Cells.MergeCells(6,1,1,3);
				sheet.Cells[6,1].Value = errorString;
				sheet.Cells[6,1].Format.Font.Bold = 2;
				sheet.Cells[6,1].Format.Font.Color = 255;
				            				
				sheet.Cells[4,7].Value = FYHeader;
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
			
			//sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			//sheet.PageSetup.CenterFooter = FOOTER_CENTER;
			//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
			
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));	
			return xlApp;
		}
		public string Getsql(string sqlTime, string sqlLocation,string WorksheetName, 
			string FYHeader, string Region, string State, string LOC,int count,string CYMonthEnd,int FiscalYear,
			string Firstquarter,string Secondquarter,string Thirdquarter,string Fourthquarter)
		{
			string sqlSR = "Select New1.Cymonth,New1.Elementid, " + 
				"Cellvalue = case when New2.cellvalue is NUll then 0 else New2.cellvalue End " + 
				"from (select T1.cymonth,T3.Elementid from " + 
				"(Select cymonth from Tcymonth where cymonth in ("+Firstquarter+","+Secondquarter+","+
				Thirdquarter+","+Fourthquarter+")) T1 " + 
				"cross join (Select elementid from Telement where elementid in (24001,24002,24003,24004,24005,24006," + 
				"24007,24008,24009,24010,24011,24012,24013,24014,24015,24016,24017, " + 
				"24018,24019,24020,24021,24022,24023,24024,24025,24026,24027,24028," +
				"24029,24030,24031,24032,24033,24034,24035,24036,24037,24039,24041," + 
				"24043,24044,24045,24046,24047,24048,24049,24050,24051,24052,24053,24054,24056,24062," + 
				"24058,24064,24060,24066,24067," + 
				"24068,24069,24070,24071,24072,24073,24074,24075,24076,24077,24078,24079,24080,24081,24082,24083,24084," + 
				"24085,24086,24087,24088,24089,24090,24091,24092,24093,24094,24095," + 
				"24096,24097,24098,24099,24100,24101,24102,24103,24104,24105,24106,24107,24108,24109,24110,24111,24119)) T3 ) New1 left join " + 
				"(Select Tm.cymonth,sum(tm.cellvalue) Cellvalue,Tm.elementid " + 
				"from $DB$.dbo.Tmeasure024 TM where Tm.elementid in (24001,24002,24003,24004,24005,24006," + 
				"24007,24008,24009,24010,24011,24012,24013,24014,24015,24016,24017," + 
				"24018,24019,24020,24021,24022,24023,24024,24025,24026,24027,24028," + 
				"24029,24030,24031,24032,24033,24034,24035,24036,24037,24039,24041," + 
				"24043,24044,24045,24046,24047,24048,24049,24050,24051,24052,24053,24054,24056,24058,24060," + 
				"24062,24064,24066,24067," + 
				"24068,24069,24070,24071,24072,24073,24074,24075,24076,24077,24078,24079,24080,24081,24082,24083,24084," + 
				"24085,24086,24087,24088,24089,24090,24091,24092,24093,24094,24095," + 
				"24096,24097,24098,24099,24100,24101,24102,24103,24104,24105,24106,24107,24108,24109,24110,24111,24119) and " + sqlTime; 
			if (sqlLocation != "")
				sqlSR += " and " + sqlLocation;
//			sqlSR += " and programid = 'fsp.fspo1.fs' and issystemestimate <> 1  group by Tm.cymonth,Tm.elementid) New2 " + 
			sqlSR += " and programid = 'SNAP-OP' and issystemestimate <> 1  group by Tm.cymonth,Tm.elementid) New2 " + 
				"on New1.cymonth = New2.cymonth and " + 
				"New1.elementid = New2.elementid order by New1.elementid,New1.cymonth asc";
			sqlSR = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlSR.ToString();
		}

		

		public string Getsqlcheck(string sqlTime, string sqlLocation,string WorksheetName, 
			string FYHeader, string Region, string State, string LOC,int count,string CYMonthEnd,string ElementId)
		{
			string sqlSRcheck = 		
				"Select sum(cellvalue) Cellvalue from $DB$.dbo.TMeasure024 TM where Tm.elementid in " +  
				ElementId + 
				"and TM." + sqlTime;
			if (sqlLocation != "")
				sqlSRcheck += " and " + sqlLocation;
			sqlSRcheck = sqlSRcheck.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			return sqlSRcheck.ToString();
		}
        
		private void BindData(string sqlTime, string sqlLocation, string WorksheetName, 
			string FYHeader, string Region, string State, string LOC,int count,string CYMonthEnd,int FiscalYear,
			string Firstquarter,string Secondquarter,string Thirdquarter,string Fourthquarter,string StateId)
		{
			DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsql(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, LOC, count,CYMonthEnd,FiscalYear,
				Firstquarter,Secondquarter,Thirdquarter,Fourthquarter));
			DataSet dataSRcheck = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				Getsqlcheck(sqlTime, sqlLocation,WorksheetName, FYHeader,  Region,  State,  LOC, count, CYMonthEnd, 
				"(24001,24002,24003,24004,24005,24006," + 
				"24007,24008,24009,24010,24011,24012,24013,24014,24015,24016,24017," + 
				"24018,24019,24020,24021,24022,24023,24024,24025,24026,24027,24028," + 
				"24029,24030,24031,24032,24033,24034,24035,24036,24037,24039,24041," + 
				"24043,24044,24045,24046,24047,24048,24049,24050,24051,24052,24053,24054,24056,24062,24058,24064,24060,24066,24067," + 
				"24068,24069,24070,24071,24072,24073,24074,24075,24076,24077,24078,24079,24080,24081,24082,24083,24084," + 
				"24085,24086,24087,24088,24089,24090,24091,24092,24093,24094,24095," + 
				"24096,24097,24098,24099,24100,24101,24102,24103,24104,24105,24106,24107,24108,24109,24110,24111,24119)"));			
			
					
			if ((dataSRcheck.Tables[0].Rows[0][0] != DBNull.Value))// || (LOC != ""))
			{
				worksheetCount++;
				sheet = createOneSheet();
				sheet.Name= WorksheetName;
// Report Header:	
				sheet.Cells[3,1].Value = Region;
				sheet.Cells[4,1].Value = State;
				sheet.Cells[5,7].Value = FYHeader;
				sheet.Cells[1,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[46,1].Value = Region;
				sheet.Cells[47,1].Value = State;
				sheet.Cells[48,7].Value = FYHeader;
				sheet.Cells[44,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[45,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[91,1].Value = Region;
				sheet.Cells[92,1].Value = State;
				sheet.Cells[93,7].Value = FYHeader;
				sheet.Cells[89,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[90,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[137,1].Value = Region;
				sheet.Cells[138,1].Value = State;
				sheet.Cells[139,7].Value = FYHeader;
				sheet.Cells[135,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[136,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[183,1].Value = Region;
				sheet.Cells[184,1].Value = State;
				sheet.Cells[185,7].Value = FYHeader;
				sheet.Cells[181,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[182,15].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				if (sqlLocation != "")
				{
				sheet.Cells[203,6].Value = "R E V I S I O N";
				sheet.Cells[204,6].Value = "DATE";
				sheet.Cells[204,8].Value = "NUMBER";
				sheet.Cells[205,5].Value = "1";
				sheet.Cells[206,5].Value = "2";
				sheet.Cells[207,5].Value = "3";
				sheet.Cells[208,5].Value = "4";
				//This is to show the bottom Revision part for the State sheets.
				
					for (int i=0;i<dataPD.Tables[0].Rows.Count;i++)
					{
						sheet.Cells[205+i,8].Value = dataPD.Tables[0].Rows[0+i][3];
						sheet.Cells[205+i,6].Value = dataPD.Tables[0].Rows[0+i][4];
					}
				}
				
				if (LOC == "")
				{
					sheet.Cells[5,11].Value = "";
					sheet.Cells[5,13].Value = "";
				}
				else
				{
					//sheet.Cells[5,11].Value = "LOC:";
					//sheet.Cells[5,13].Value = LOC;
					//sheet.Cells[48,11].Value = "LOC:";
					//sheet.Cells[48,13].Value = LOC;
					//sheet.Cells[93,11].Value = "LOC:";
					//sheet.Cells[93,13].Value = LOC;
					//sheet.Cells[139,11].Value = "LOC:";
					//sheet.Cells[139,13].Value = LOC;
					//sheet.Cells[185,11].Value = "LOC:";
					//sheet.Cells[185,13].Value = LOC;
				}
							
				//For form 209, but here all the shaded elementids are hard coded in the template with the value 0.
				for(int i=0;i<dataSR.Tables[0].Rows.Count;i++)
				{//here until 12th section, we populate the data in excel for report FSFA006R1, 
					//from 13th section its for report FSFA007R1.
					if (i < (count * 1)) 
					{						
						sheet.Cells[(10-(count*0))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 2)) && (i >= (count * 1)))
					{
						sheet.Cells[(10-(count*1))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 3)) && (i >= (count * 2)))
					{
						sheet.Cells[(10-(count*2))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 4)) && (i >= (count * 3)))
					{					
						sheet.Cells[(10-(count*3))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 5)) && (i >= (count * 4)))
					{					
						sheet.Cells[(10-(count*4))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 6)) && (i >= (count * 5)))
					{					
						sheet.Cells[(10-(count*5))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//2nd section
					else if ((i < (count * 7)) && (i >= (count * 6)))
					{					
						sheet.Cells[(15-(count*6))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 8)) && (i >= (count * 7)))
					{					
						sheet.Cells[(15-(count*7))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 9)) && (i >= (count * 8)))
					{					
						sheet.Cells[(15-(count*8))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 10)) && (i >= (count * 9)))
					{					
						sheet.Cells[(15-(count*9))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 11)) && (i >= (count * 10)))
					{					
						sheet.Cells[(15-(count*10))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 12)) && (i >= (count * 11)))
					{					
						sheet.Cells[(15-(count*11))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//3rd section
					else if ((i < (count * 13)) && (i >= (count * 12)))
					{					
						sheet.Cells[(21-(count*12))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 14)) && (i >= (count * 13)))
					{					
						sheet.Cells[(21-(count*13))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 15)) && (i >= (count * 14)))
					{					
						sheet.Cells[(21-(count*14))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 16)) && (i >= (count * 15)))
					{					
						sheet.Cells[(21-(count*15))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 17)) && (i >= (count * 16)))
					{					
						sheet.Cells[(21-(count*16))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 18)) && (i >= (count * 17)))
					{					
						sheet.Cells[(21-(count*17))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//4th section
					else if ((i < (count * 19)) && (i >= (count * 18)))
					{					
						sheet.Cells[(27-(count*18))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 20)) && (i >= (count * 19)))
					{					
						sheet.Cells[(27-(count*19))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 21)) && (i >= (count * 20)))
					{					
						sheet.Cells[(27-(count*20))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 22)) && (i >= (count * 21)))
					{					
						sheet.Cells[(27-(count*21))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 23)) && (i >= (count * 22)))
					{					
						sheet.Cells[(27-(count*22))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 24)) && (i >= (count * 23)))
					{					
						sheet.Cells[(27-(count*23))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//5th section
					else if ((i < (count * 25)) && (i >= (count * 24)))
					{					
						sheet.Cells[(33-(count*24))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 26)) && (i >= (count * 25)))
					{					
						sheet.Cells[(33-(count*25))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 27)) && (i >= (count * 26)))
					{					
						sheet.Cells[(33-(count*26))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 28)) && (i >= (count * 27)))
					{					
						sheet.Cells[(33-(count*27))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 29)) && (i >= (count * 28)))
					{					
						sheet.Cells[(33-(count*28))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 30)) && (i >= (count * 29)))
					{					
						sheet.Cells[(33-(count*29))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//6th section
					else if ((i < (count * 31)) && (i >= (count * 30)))
					{					
						sheet.Cells[(39-(count*30))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 32)) && (i >= (count * 31)))
					{					
						sheet.Cells[(39-(count*31))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 33)) && (i >= (count * 32)))
					{					
						sheet.Cells[(39-(count*32))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 34)) && (i >= (count * 33)))
					{					
						sheet.Cells[(39-(count*33))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 35)) && (i >= (count * 34)))
					{					
						sheet.Cells[(39-(count*34))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 36)) && (i >= (count * 35)))
					{					
						sheet.Cells[(39-(count*35))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//7th section
					else if ((i < (count * 37)) && (i >= (count * 36)))
					{					
						sheet.Cells[(53-(count*36))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					
					else if ((i < (count * 38)) && (i >= (count * 37)))
					{					
						sheet.Cells[(53-(count*37))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					
					else if ((i < (count * 39)) && (i >= (count * 38)))
					{					
						sheet.Cells[(53-(count*38))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					
						//8th section
					else if ((i < (count * 40)) && (i >= (count * 39)))
					{					
						sheet.Cells[(59-(count*39))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 41)) && (i >= (count * 40)))
					{					
						sheet.Cells[(59-(count*40))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 42)) && (i >= (count * 41)))
					{					
						sheet.Cells[(59-(count*41))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 43)) && (i >= (count * 42)))
					{					
						sheet.Cells[(59-(count*42))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 44)) && (i >= (count * 43)))
					{					
						sheet.Cells[(59-(count*43))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 45)) && (i >= (count * 44)))
					{					
						sheet.Cells[(59-(count*44))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//9th section
					else if ((i < (count * 46)) && (i >= (count * 45)))
					{					
						sheet.Cells[(65-(count*45))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 47)) && (i >= (count * 46)))
					{					
						sheet.Cells[(65-(count*46))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 48)) && (i >= (count * 47)))
					{					
						sheet.Cells[(65-(count*47))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 49)) && (i >= (count * 48)))
					{					
						sheet.Cells[(65-(count*48))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 50)) && (i >= (count * 49)))
					{					
						sheet.Cells[(65-(count*49))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 51)) && (i >= (count * 50)))
					{					
						sheet.Cells[(65-(count*50))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//10th section
					
					else if ((i < (count * 52)) && (i >= (count * 51)))
					{					
						//sheet.Cells[(71-(count*51))+i,5].Value = dataSR.Tables[0].Rows[i][2];
						one1 = Convert.ToDecimal(dataSR.Tables[0].Rows[204][2]);
						one2 = Convert.ToDecimal(dataSR.Tables[0].Rows[205][2]);
						one3 = Convert.ToDecimal(dataSR.Tables[0].Rows[206][2]);
						one4 = Convert.ToDecimal(dataSR.Tables[0].Rows[207][2]);
					}
					else if ((i < (count * 53)) && (i >= (count * 52)))
					{					
						//sheet.Cells[(71-(count*52))+i,8].Value = dataSR.Tables[0].Rows[i][2];
						one5 = Convert.ToDecimal(dataSR.Tables[0].Rows[208][2]);
						one6 = Convert.ToDecimal(dataSR.Tables[0].Rows[209][2]);
						one7 = Convert.ToDecimal(dataSR.Tables[0].Rows[210][2]);
						one8 = Convert.ToDecimal(dataSR.Tables[0].Rows[211][2]);
					}
					else if ((i < (count * 54)) && (i >= (count * 53)))
					{					
						//sheet.Cells[(71-(count*53))+i,11].Value = dataSR.Tables[0].Rows[i][2];
						one9 = Convert.ToDecimal(dataSR.Tables[0].Rows[212][2]);
						one10 = Convert.ToDecimal(dataSR.Tables[0].Rows[213][2]);
						one11 = Convert.ToDecimal(dataSR.Tables[0].Rows[214][2]);
						one12 = Convert.ToDecimal(dataSR.Tables[0].Rows[215][2]);
					}
						//11th section
					else if ((i < (count * 55)) && (i >= (count * 54)))
					{					
						//sheet.Cells[(77-(count*54))+i,4].Value = dataSR.Tables[0].Rows[i][2];
						one13 = Convert.ToDecimal(dataSR.Tables[0].Rows[216][2]);
						one14 = Convert.ToDecimal(dataSR.Tables[0].Rows[217][2]);
						one15 = Convert.ToDecimal(dataSR.Tables[0].Rows[218][2]);
						one16 = Convert.ToDecimal(dataSR.Tables[0].Rows[219][2]);
					}
					else if ((i < (count * 56)) && (i >= (count * 55)))
					{					
						//sheet.Cells[(77-(count*55))+i,5].Value = dataSR.Tables[0].Rows[i][2];
						one17 = Convert.ToDecimal(dataSR.Tables[0].Rows[220][2]);
						one18 = Convert.ToDecimal(dataSR.Tables[0].Rows[221][2]);
						one19 = Convert.ToDecimal(dataSR.Tables[0].Rows[222][2]);
						one20 = Convert.ToDecimal(dataSR.Tables[0].Rows[223][2]);
					}
					else if ((i < (count * 57)) && (i >= (count * 56)))
					{					
						//sheet.Cells[(77-(count*56))+i,7].Value = dataSR.Tables[0].Rows[i][2];
						one21 = Convert.ToDecimal(dataSR.Tables[0].Rows[224][2]);
						one22 = Convert.ToDecimal(dataSR.Tables[0].Rows[225][2]);
						one23 = Convert.ToDecimal(dataSR.Tables[0].Rows[226][2]);
						one24 = Convert.ToDecimal(dataSR.Tables[0].Rows[227][2]);
					}
						//now from here is 11th section
					else if ((i < (count * 58)) && (i >= (count * 57)))
					{					
						sheet.Cells[(77-(count*57))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 59)) && (i >= (count * 58)))
					{					
						sheet.Cells[(77-(count*58))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 60)) && (i >= (count * 59)))
					{					
						sheet.Cells[(77-(count*59))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 61)) && (i >= (count * 60)))
					{					
						sheet.Cells[(77-(count*60))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 62)) && (i >= (count * 61)))
					{					
						sheet.Cells[(77-(count*61))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 63)) && (i >= (count * 62)))
					{					
						sheet.Cells[(77-(count*62))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//12th section
					else if ((i < (count * 64)) && (i >= (count * 63)))
					{					
						sheet.Cells[(83-(count*63))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 65)) && (i >= (count * 64)))
					{					
						sheet.Cells[(83-(count*64))+i,6].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 66)) && (i >= (count * 65)))
					{					
						sheet.Cells[(83-(count*65))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 67)) && (i >= (count * 66)))
					{					
						sheet.Cells[(83-(count*66))+i,9].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 68)) && (i >= (count * 67)))
					{					
						sheet.Cells[(83-(count*67))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 69)) && (i >= (count * 68)))
					{					
						sheet.Cells[(83-(count*68))+i,12].Value = dataSR.Tables[0].Rows[i][2];
					}
						//13th section
					else if ((i < (count * 70)) && (i >= (count * 69)))
					{					
						sheet.Cells[(98-(count*69))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 71)) && (i >= (count * 70)))
					{					
						sheet.Cells[(98-(count*70))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 72)) && (i >= (count * 71)))
					{					
						sheet.Cells[(98-(count*71))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 73)) && (i >= (count * 72)))
					{					
						sheet.Cells[(104-(count*72))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 74)) && (i >= (count * 73)))
					{					
						sheet.Cells[(104-(count*73))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 75)) && (i >= (count * 74)))
					{					
						sheet.Cells[(104-(count*74))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 76)) && (i >= (count * 75)))
					{					
						sheet.Cells[(110-(count*75))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 77)) && (i >= (count * 76)))
					{					
						sheet.Cells[(110-(count*76))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 78)) && (i >= (count * 77)))
					{					
						sheet.Cells[(110-(count*77))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 79)) && (i >= (count * 78)))
					{					
						sheet.Cells[(116-(count*78))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 80)) && (i >= (count * 79)))
					{					
						sheet.Cells[(116-(count*79))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 81)) && (i >= (count * 80)))
					{					
						sheet.Cells[(116-(count*80))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 82)) && (i >= (count * 81)))
					{					
						sheet.Cells[(122-(count*81))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 83)) && (i >= (count * 82)))
					{					
						sheet.Cells[(122-(count*82))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 84)) && (i >= (count * 83)))
					{					
						sheet.Cells[(122-(count*83))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 85)) && (i >= (count * 84)))
					{					
						sheet.Cells[(128-(count*84))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 86)) && (i >= (count * 85)))
					{					
						sheet.Cells[(128-(count*85))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 87)) && (i >= (count * 86)))
					{					
						sheet.Cells[(128-(count*86))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 88)) && (i >= (count * 87)))
					{					
						sheet.Cells[(144-(count*87))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 89)) && (i >= (count * 88)))
					{					
						sheet.Cells[(144-(count*88))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 90)) && (i >= (count * 89)))
					{					
						sheet.Cells[(144-(count*89))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 91)) && (i >= (count * 90)))
					{					
						sheet.Cells[(150-(count*90))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 92)) && (i >= (count * 91)))
					{					
						sheet.Cells[(150-(count*91))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 93)) && (i >= (count * 92)))
					{					
						sheet.Cells[(150-(count*92))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 94)) && (i >= (count * 93)))
					{					
						sheet.Cells[(162-(count*93))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 95)) && (i >= (count * 94)))
					{					
						sheet.Cells[(162-(count*94))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 96)) && (i >= (count * 95)))
					{					
						sheet.Cells[(162-(count*95))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 97)) && (i >= (count * 96)))
					{					
						sheet.Cells[(168-(count*96))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 98)) && (i >= (count * 97)))
					{					
						sheet.Cells[(168-(count*97))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 99)) && (i >= (count * 98)))
					{					
						sheet.Cells[(168-(count*98))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 100)) && (i >= (count * 99)))
					{					
						sheet.Cells[(174-(count*99))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 101)) && (i >= (count * 100)))
					{					
						sheet.Cells[(174-(count*100))+i,8].Value = dataSR.Tables[0].Rows[i][2];
					}
					else if ((i < (count * 102)) && (i >= (count * 101)))
					{					
						sheet.Cells[(174-(count*101))+i,11].Value = dataSR.Tables[0].Rows[i][2];
					}

					else if ((i < (count * 103)) && (i >= (count * 102)))
					{					
						sheet.Cells[(190-(count*102))+i,5].Value = dataSR.Tables[0].Rows[i][2];
					}
					
				}
				/////This is to get the sum of elementids for the collected 10th section.
				for(int i=0;i<count;i++)
				{
					sheet.Cells[71,6].Value = one1 + one13;
					sheet.Cells[72,6].Value = one2 + one14;
					sheet.Cells[73,6].Value = one3 + one15;
					sheet.Cells[74,6].Value = one4 + one16;
					sheet.Cells[71,9].Value = one5 + one17;
					sheet.Cells[72,9].Value = one6 + one18;
					sheet.Cells[73,9].Value = one7 + one19;
					sheet.Cells[74,9].Value = one8 + one20;
					sheet.Cells[71,12].Value = one9 + one21;
					sheet.Cells[72,12].Value = one10 + one22;
					sheet.Cells[73,12].Value = one11 + one23;
					sheet.Cells[74,12].Value = one12 + one24;
				}
			
			}
		}
		public string GetsqlPD(string StateId,string Firstquarter,string Secondquarter,string Thirdquarter,string Fourthquarter)
		{
			string sqlPD = "Select formid,agencyid,forcymonth,"+
				"revision = case when len(('0'+cast(revision as char(2))) ) > 2 then cast(revision as char(2)) else ('0'+cast(revision as char(2))) end, " + 
				"processdate  from fsubmissionmaxrevision('209') " + 
				"where forcymonth in ("+Firstquarter+","+Secondquarter+","+Thirdquarter+","+
				Fourthquarter+") and substring(agencyid,1,2) = " + StateId + 
				" order by forcymonth";
			return sqlPD.ToString();
				
		}

		private void BindDataPD(string Firstquarter,string Secondquarter,string Thirdquarter,string Fourthquarter,string StateId)
		{			
			dataPD = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
				GetsqlPD(StateId,Firstquarter,Secondquarter,Thirdquarter,Fourthquarter));
			
		}

		private string GetLetterOfCredit(string StateId)
		{
			string sql = "SELECT DISTINCT LOC.LetterOfCreditNumber, COUNT(*) AS Count " +
				"FROM TLetterOfCredit LOC INNER JOIN TAgency_Program_FormWhen APFW ON " +
				"LOC.AgencyId = APFW.AgencyId " +
				"INNER JOIN TAgency A ON LOC.AgencyId = A.AgencyID " +
				"WHERE A.StateId = " + StateId + " " +
//				"AND LOC.ProgramId = 'FSP.FSPO1.FS' " +
				"AND LOC.ProgramId = 'SNAP-OP' " +
				"AND APFW.FormId IN ('46', '259', '250') " +
				"AND APFW.ProgramId <> 'FSP.46' " +
				"AND '" + CYMonthStart + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " +
				"AND '" + CYMonthEnd + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " + 
				"AND '" + CYMonthStart + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
				"AND '" + CYMonthEnd + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " + 
				"GROUP BY LOC.LetterOfCreditNumber " +
				"ORDER BY Count DESC";

			SqlDataReader dr = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			if (dr.HasRows)
			{
				dr.Read();
				return dr[0].ToString();
			}
			else
				return "";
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
			//sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,43,16); 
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
