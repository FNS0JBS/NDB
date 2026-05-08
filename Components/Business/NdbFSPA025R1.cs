using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA025R1 : NdbReport {
		const int WORKSHEET_COUNT = 100;

		string sqlTime, sqlLocation;
		string[] WorksheetNames = new string[WORKSHEET_COUNT];
		int worksheetCount;
		bool n08 = false;

		public NdbFSPA025R1() 
		{
			this.ReportName = "FSPA025R1";
		}

		public override SAExcelApplication GenerateWorkBook() {
			string sql, Region, State, WorksheetName;
			int timeStrYear;

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string FYHeader = "FISCAL YEAR: " + timeStr.Substring(0,4);
			int reportYear = Convert.ToInt32(timeStr.Substring(0,4));
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			sqlTime = "CYMONTH = '" + reportYear + "09'";


			xlApp = new SAExcelApplication();
			if(Convert.ToInt32(timeStr)>2007)
			{
				n08 = true;
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA025R108.xlsx", false);
			}
			else 
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA025R1.xlsx", false);


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/

				for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
				{
					DataTable dtRegion = dsRegion.Tables[0];
					Region = dtRegion.Rows[i][1].ToString();

					//
					//	State Total
					//
					sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + dtRegion.Rows[i][0];
					SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					while (drState.Read())
					{
						string StateId = drState[0].ToString();
						sqlLocation = "AND StateId = " + StateId;
						WorksheetName = drState[2].ToString();
						State = drState[1].ToString();
						BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
					}
					
					//
					//	Regional Total
					//
					sqlLocation = "AND RegionId = " + dtRegion.Rows[i][0].ToString();
					WorksheetName = dtRegion.Rows[i][2].ToString();
					State = "";
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}
				
				
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}
			else if (locationStr == "0")
			{
				/***********
				 * US Total
				 **********/
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}			
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				/**********
				 * Region
				 *********/
				Region = GetRegionName(dsRegion, locationStr);

				//
				//	Process individual states within the selected region
				//
				sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + locationStr;
				SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				while (drState.Read())
				{
					string StateId = drState[0].ToString();
					sqlLocation = "AND StateId = " + StateId;
					WorksheetName = drState[2].ToString();
					State = drState[1].ToString();
					BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}

				//
				//  Region Total
				//
				sqlLocation = "AND RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dsRegion, locationStr);
				State = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

				//
				//	US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}			
			else if (Convert.ToInt32(locationStr) > 0) 
			{
				/**********
				 * State
				 *********/

				//
				//	Process the selected individual state
				//
				sqlLocation = "AND StateId = " + locationStr;
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				string RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
				State = dsState.Tables[0].Rows[0][3].ToString();
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
				//BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

				//
				//	Regional Total
				//
				sqlLocation = "AND RegionId = " + RegionId;
				WorksheetName = RegionShortname;
				State = "";
				//BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				//BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}


			if (worksheetCount == 0)
			{
				SAWorksheet sheet = xlApp.Worksheets[1];
				sheet.Cells[2,1].Value = "";		//Region
				sheet.Cells[3,1].Value = "";		//State
				sheet.Cells[3,3].Value = "";		//Period Covered
				sheet.Cells[4,3].Value = FYHeader;
				sheet.Cells[5,3].Value = "";		//Revision and Stamp Date
				sheet.Cells[1,10].Value = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,10].Value = "TIME:    " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

				for (int row=8; row<=32; row++)
					for (int col=1; col<=10; col++)
					{
						sheet.Cells[row, col].ClearContents();
						sheet.Cells[row, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
					}
                //sheet.Cells.get_Range(8,1,1,10).MergeCells();
				sheet.Cells[6,1].Format.Font.Size = 8;
				sheet.Cells[6,1].Format.WrapText = 0;
				sheet.Cells[6,1].Format.Font.Bold = 0;
				sheet.Cells[6,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[6,1].Value = "No data found for the selected criteria";
			}
			else
			{
				/*
				 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
				 * (i.e. region or state) name
				 */
				int index = 0;
				for (int i = 1; i < WORKSHEET_COUNT-1; i++)
				{
					if (WorksheetNames[i] != null)
					{
						if (WorksheetNames[i] == WorksheetNames[i+1])
						{
							index++;
							WorksheetNames[i] += " (" + index.ToString() + ")";
							if ((i+1) == (WORKSHEET_COUNT-1))
							{
								index++;
								WorksheetNames[i+1] += " (" + index.ToString() + ")";
							}
						}
						else
						{
							if ((i > 1) && (WorksheetNames[i-1].IndexOf(WorksheetNames[i]) >= 0))
							{
								index++;
								WorksheetNames[i] += " (" + index.ToString() + ")";
							}
							index = 0;
						}
					}
					else break;
				}
			}

			for (int i=1; i<=worksheetCount; i++)
			{
				SAWorksheet sheet = xlApp.Worksheets[i];
				sheet.Name = WorksheetNames[i];
				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
                //sheet.PageSetup.LeftFooter = FOOTER_LEFT;
                //sheet.PageSetup.CenterFooter = FOOTER_CENTER;
			}

			return xlApp;
		}

//		private void BindByBenefitType(string sqlTime, string sqlLocation, 
//			                           string WorksheetName, string FYHeader, string Region, string State)
//		{
//			string BenefitType, ProgramId, LOC;
//			sqlBenefitType = "ProgramId = 'FSP.FSPO1.FS'";
//			ProgramId = "FSP.FSPO1.FS";
//			BenefitType = "FOOD STAMP OPERATIONAL";
////***
////*** Disable LOC
////***
////			if (State != "")
////			{
////				string StateId = sqlLocation.Substring(sqlLocation.Length-2);
////				LOC = GetLetterOfCredit(StateId, "FSP.FSPO1.FS");
////			}
////			else
////				LOC = "";
//			//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, BenefitType, ProgramId, LOC);
////***
////*** END Disable LOC
////***
//			BindData(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, BenefitType, ProgramId);
//		}


//***
//*** Disable LOC
//***
//		private void BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
//			                  string WorksheetName, string FYHeader, string Region, string State, 
//			                  string BenefitType, string ProgramId, string LOC)
//***
//*** END Disable LOC
//***
//		private void BindData(string sqlTime, string sqlLocation, 
//	  						  string WorksheetName, string FYHeader, string Region, string State, 
//							  string BenefitType, string ProgramId)
		private void BindData(string sqlTime, string sqlLocation, 
			                  string WorksheetName, string FYHeader, string Region, string State)
		{
			string sql = "";

			if (Region == "National Total")
			{
				sql = "SELECT ElementId, SUM(CellValue) " +
					  "FROM $DB$..TMeasure029 " +
					  "WHERE ElementId BETWEEN 29001 AND 29062 " +
					  "AND $Time$ " +
					  "GROUP BY ElementId " +
					  "ORDER BY ElementId";
			}
			else 
			{
				Region = "Region:  " + Region.Replace("Region", "").Trim();

				if (State == "") 
				{
					sql = "SELECT ElementId, SUM(CellValue) " +
 						  "FROM $DB$..TMeasure029 " +
						  "WHERE ElementId BETWEEN 29001 AND 29062 " +
						  "AND $Time$ " +
						  "$Location$ " +
						  "GROUP BY ElementId " +
						  "ORDER BY ElementId";
				}
				else
				{
					State = "State:  " + State;
					sql = "SELECT TM.ElementID, TM.CellValue, TM.CYMonth, " +
						         "TS.ForCYMonth, TS.Revision, TS.StampDate " +
						  "FROM $DB$..TMeasure029 TM INNER JOIN TSubmission366B TS " +
						       "ON TM.SubmissionId = TS.SubmissionID " +
						  "WHERE ElementId BETWEEN 29001 AND 29062 " +
						  "AND $Time$ " +
						  "$Location$ " +
						  "ORDER BY TM.ElementId";
				}
			}

			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql = sql.Replace("$Time$", sqlTime);
			sql = sql.Replace("$Location$", sqlLocation);


			DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);


			if (dataSR.Tables[0].Rows.Count > 0)
			{
				worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet = createOneSheet();

				DataTable dt = dataSR.Tables[0];
				if (sql.IndexOf("StampDate") > 0)
				{
					/*
					 * On worksheets showing state data, header should inlucde "PERIOD COVERED",
					 * and "REVISION/STAMP DATE" information.
					 */
					string forCYMonth = dt.Rows[0][3].ToString();
					int revision = Convert.ToInt32(dt.Rows[0][4]);
					DateTime stampDate = Convert.ToDateTime(dt.Rows[0][5]);

					sheet.Cells[2,1].Value = Region;
					sheet.Cells[3,1].Value = State;
					sheet.Cells[3,3].Value = "PERIOD COVERED:  " + GetPeriodCoveredStartDate(forCYMonth) +
						                     " - " + GetPeriodCoveredEndDate(forCYMonth);
					sheet.Cells[4,3].Value = FYHeader;
					sheet.Cells[5,3].Value = "REVISION:  " + revision.ToString("00") + "        " +
						                     "STAMP DATE:  " + stampDate.ToString("MM/dd/yyyy");
					sheet.Cells[1,10].Value = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[2,10].Value = "TIME:    " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
				}
				else
				{
					/*
					 * Omit "PERIOD COVERED" and "REVISION/STAMP DATE" header information on
					 * worksheets showing regional or US data.
					 */
					sheet.Cells[2,1].Value = Region;
					sheet.Cells[3,1].Value = "";		//State Name
					sheet.Cells[3,3].Value = "";		//Period Covered
					sheet.Cells[4,3].Value = FYHeader;
					sheet.Cells[5,3].Value = "";		//Revision; Stamp Date
					sheet.Cells[1,10].Value = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[2,10].Value = "TIME:    " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
				}

//***
//*** Disable LOC
//***
//				if (LOC != "")
//					sheet.Cells[4,14].Value = "LOC:  " + LOC;
//				else
//					sheet.Cells[4,14].Value = "";
//***
//*** END Disable LOC
//***
				if(!n08)
				{
					/*
					 * Initialize all values to zero
					 */
                    //for (int row=11; row<=14; row++)
                    //    for (int col=2; col<=10; col++)
                    //        sheet.Cells[row,col].Value = "0";
					//-----------------------------------------
					for (int col=2; col<=10; col+=2)
						sheet.Cells[19,col].Value = "0";
					//-----------------------------------------
                    //for (int row=24; row<=26; row++)
                    //{
                    //    sheet.Cells[row,2].Value = "0";
                    //    sheet.Cells[row,3].Value = "0";
                    //    sheet.Cells[row,4].Value = "0";
                    //    sheet.Cells[row,6].Value = "0";
                    //    sheet.Cells[row,8].Value = "0";
                    //    sheet.Cells[row,10].Value = "0";
                    //}
					//-----------------------------------------
					sheet.Cells[31,2].Value = "0";
					sheet.Cells[31,3].Value = "0";
					sheet.Cells[31,4].Value = "0";
					sheet.Cells[31,6].Value = "0";
					sheet.Cells[31,7].Value = "0";
					sheet.Cells[31,8].Value = "0";
					sheet.Cells[31,9].Value = "0";
					sheet.Cells[31,10].Value = "0";
					//-----------------------------------------
					sheet.Cells[32,2].Value = "0";
					sheet.Cells[32,3].Value = "0";
					sheet.Cells[32,4].Value = "0";
					sheet.Cells[32,6].Value = "0";
					sheet.Cells[32,7].Value = "0";
					sheet.Cells[32,8].Value = "0";
					sheet.Cells[32,9].Value = "0";
			

					for (int i=0; i<dt.Rows.Count; i++)
					{
						switch (dt.Rows[i][0].ToString())
						{
							case "29001": sheet.Cells[11,2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29002": sheet.Cells[11, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29003": sheet.Cells[11, 5].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29004": sheet.Cells[11, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29005": sheet.Cells[11, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29006": sheet.Cells[11, 9].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29007": sheet.Cells[12, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29008": sheet.Cells[12, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29009": sheet.Cells[12, 5].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29010": sheet.Cells[12, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29011": sheet.Cells[12, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29012": sheet.Cells[12, 9].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29013": sheet.Cells[13, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29014": sheet.Cells[13, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29015": sheet.Cells[13, 5].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29016": sheet.Cells[13, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29017": sheet.Cells[13, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29018": sheet.Cells[13, 9].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29019": sheet.Cells[19, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29020": sheet.Cells[19, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29021": sheet.Cells[19, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29022": sheet.Cells[19, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29023": sheet.Cells[19, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29024": sheet.Cells[24, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29025": sheet.Cells[24, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29026": sheet.Cells[24, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29027": sheet.Cells[24, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29028": sheet.Cells[24, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29029": sheet.Cells[24, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29030": sheet.Cells[25, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29031": sheet.Cells[25, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29032": sheet.Cells[25, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29033": sheet.Cells[25, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29034": sheet.Cells[25, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29035": sheet.Cells[25, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29036": sheet.Cells[31, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29037": sheet.Cells[31, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29038": sheet.Cells[31, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29039": sheet.Cells[31, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29040": sheet.Cells[31, 7].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29041": sheet.Cells[31, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29042": sheet.Cells[31, 9].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29043": sheet.Cells[31, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29044": sheet.Cells[32, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29045": sheet.Cells[32, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29046": sheet.Cells[32, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29047": sheet.Cells[32, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break; ;
                            case "29048": sheet.Cells[32, 7].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29049": sheet.Cells[32, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29050": sheet.Cells[32, 9].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
						}
					}
				}
				else
				{
					/*	New Version
					 * Initialize all values to zero
					 */
                    //for (int row=10; row<=12; row++)
                    //    for (int col=2; col<=8; col++)
                    //        sheet.Cells[row,col].Value = "0";
					
                    //sheet.Cells[13,2].Value = "0";
					//-----------------------------------------
					for (int col=2; col<=8; col++)
						sheet.Cells[19,col].Value = "0";
					//-----------------------------------------
                    //for (int row=24; row<=26; row++)
                    //{
                    //    sheet.Cells[row,2].Value = "0";
                    //    sheet.Cells[row,3].Value = "0";
                    //    sheet.Cells[row,4].Value = "0";
                    //    sheet.Cells[row,6].Value = "0";
                    //    sheet.Cells[row,8].Value = "0";
                    //    sheet.Cells[row,10].Value = "0";
                    //}
					//-----------------------------------------
					sheet.Cells[31,2].Value = "0";
					sheet.Cells[31,3].Value = "0";
					sheet.Cells[31,4].Value = "0";
					sheet.Cells[31,6].Value = "0";
					sheet.Cells[31,7].Value = "0";
					sheet.Cells[31,8].Value = "0";
					sheet.Cells[31,9].Value = "0";
					sheet.Cells[31,10].Value = "0";
					//-----------------------------------------
					sheet.Cells[32,2].Value = "0";
					sheet.Cells[32,3].Value = "0";
					sheet.Cells[32,4].Value = "0";
					sheet.Cells[32,6].Value = "0";
					sheet.Cells[32,7].Value = "0";
					sheet.Cells[32,8].Value = "0";
					sheet.Cells[32,9].Value = "0";
			

					for (int i=0; i<dt.Rows.Count; i++)
					{
						switch (dt.Rows[i][0].ToString())
						{
							/*case "29001": sheet.Cells[11,2].Value = dt.Rows[i][1].ToString(); break;
							case "29002": sheet.Cells[11,3].Value = dt.Rows[i][1].ToString(); break;
							case "29003": sheet.Cells[11,5].Value = dt.Rows[i][1].ToString(); break;
							case "29004": sheet.Cells[11,6].Value = dt.Rows[i][1].ToString(); break;
							case "29005": sheet.Cells[11,8].Value = dt.Rows[i][1].ToString(); break;
							case "29006": sheet.Cells[11,9].Value = dt.Rows[i][1].ToString(); break;
								//------------------------------------------------------------------------
							case "29007": sheet.Cells[12,2].Value = dt.Rows[i][1].ToString(); break;
							case "29008": sheet.Cells[12,3].Value = dt.Rows[i][1].ToString(); break;
							case "29009": sheet.Cells[12,5].Value = dt.Rows[i][1].ToString(); break;
							case "29010": sheet.Cells[12,6].Value = dt.Rows[i][1].ToString(); break;
							case "29011": sheet.Cells[12,8].Value = dt.Rows[i][1].ToString(); break;
							case "29012": sheet.Cells[12,9].Value = dt.Rows[i][1].ToString(); break;
								//------------------------------------------------------------------------
							case "29013": sheet.Cells[13,2].Value = dt.Rows[i][1].ToString(); break;
							case "29014": sheet.Cells[13,3].Value = dt.Rows[i][1].ToString(); break;
							case "29015": sheet.Cells[13,5].Value = dt.Rows[i][1].ToString(); break;
							case "29016": sheet.Cells[13,6].Value = dt.Rows[i][1].ToString(); break;
							case "29017": sheet.Cells[13,8].Value = dt.Rows[i][1].ToString(); break;
							case "29018": sheet.Cells[13,9].Value = dt.Rows[i][1].ToString(); break; */
								//------------------------------------------------------------------------
                            case "29019": sheet.Cells[19, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29020": sheet.Cells[19, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29021": sheet.Cells[19, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29022": sheet.Cells[19, 5].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29023": sheet.Cells[19, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29024": sheet.Cells[24, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29025": sheet.Cells[24, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29026": sheet.Cells[24, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29027": sheet.Cells[24, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29028": sheet.Cells[24, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29029": sheet.Cells[24, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29030": sheet.Cells[25, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29031": sheet.Cells[25, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29032": sheet.Cells[25, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29033": sheet.Cells[25, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29034": sheet.Cells[25, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29035": sheet.Cells[25, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29036": sheet.Cells[31, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29037": sheet.Cells[31, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29038": sheet.Cells[31, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29039": sheet.Cells[31, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29040": sheet.Cells[31, 7].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29041": sheet.Cells[31, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29042": sheet.Cells[31, 9].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29043": sheet.Cells[31, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
								//------------------------------------------------------------------------
                            case "29044": sheet.Cells[32, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29045": sheet.Cells[32, 3].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29046": sheet.Cells[32, 4].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29047": sheet.Cells[32, 6].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29048": sheet.Cells[32, 7].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29049": sheet.Cells[32, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29050": sheet.Cells[32, 9].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;

							//New Version
                            case "29052": sheet.Cells[10, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29053": sheet.Cells[10, 5].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29054": sheet.Cells[10, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29055": sheet.Cells[11, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29056": sheet.Cells[11, 5].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29057": sheet.Cells[11, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29058": sheet.Cells[12, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29059": sheet.Cells[12, 5].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29060": sheet.Cells[12, 8].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29061": sheet.Cells[13, 2].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;
                            case "29062": sheet.Cells[19, 10].Value = Convert.ToDecimal(dt.Rows[i][1].ToString()); break;


						}
					}
				}

			}	
		}


		private string GetRegionName(DataSet dsRegion, string RegionId)
		{
			string RegionName = "";

			if (dsRegion.Tables[0].Rows.Count > 0)
			{
				for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
				{
					if (dsRegion.Tables[0].Rows[i][0].ToString() == RegionId)
					{
						RegionName = dsRegion.Tables[0].Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}

		private string GetRegionShortName(DataSet dsRegion, string RegionId)
		{
			string Name = "";

			if (dsRegion.Tables[0].Rows.Count > 0)
			{
				for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
				{
					if (dsRegion.Tables[0].Rows[i][0].ToString() == RegionId)
					{
						Name = dsRegion.Tables[0].Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}

		private DataSet GetProgramsByBenefitType(bool IsCoupon, string LocationId, string CYMonthStart, string CYMonthEnd)
		{
			string sql, sqlBenefitType;
			
			if (IsCoupon)
				sqlBenefitType = "BenefitId = 'FS'";
			else
				sqlBenefitType = "BenefitId IN ('CA','EB','FP')";

			if (Convert.ToInt32(LocationId) > 0)	// State
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " +
					"AND A.StateId = " + LocationId + " " +
					"AND APFW.FormId IN ('46', '388') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd";
			}
			else	// Region
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TState S, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " +
					"AND A.StateId = S.StateId " +
					"AND S.RegionId = " + LocationId + " " +
					"AND APFW.FormId IN ('46', '388') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd";
			}

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}


		private SAWorksheet createOneSheet() 
		{
			if (worksheetCount > 1 ) 
				xlApp.Worksheets[worksheetCount-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetCount]; 
			sheet.ShowGridlines = 0;

			return sheet; 
		}


		private string GetPeriodCoveredStartDate(string endCYMonth)
		{
			int year = Convert.ToInt32(endCYMonth.Substring(0,4)) - 1;
			int month = Convert.ToInt32(endCYMonth.Substring(4,2));
            if (month <= 11)
				month++;
			else
				month = 1;

			return month.ToString("00") + "/01/" + year.ToString();
		}

		private string GetPeriodCoveredEndDate(string endCYMonth)
		{
			string year = endCYMonth.Substring(0,4);
			string month = endCYMonth.Substring(4,2);
			string day = "";

			switch (month)
			{
				case "01":
				case "03":
				case "05":
				case "07":
				case "08":
				case "10":
				case "12": day = "31";
					       break;
				case "02": if ((Convert.ToInt32(year) % 4) == 0)
							  day = "29";
						   else
							  day = "28";
					       break;
				default:   day = "30";
						   break;
			}

			return month + "/" + day + "/" + year;
		}

//		private string GetLetterOfCredit(string StateId, string ProgramId)
//		{
//			string sql = "SELECT DISTINCT LOC.LetterOfCreditNumber, COUNT(*) AS Count " +
//				"FROM TLetterOfCredit LOC INNER JOIN TAgency_Program_FormWhen APFW ON " +
//				"LOC.AgencyId = APFW.AgencyId " +
//				"INNER JOIN TAgency A ON LOC.AgencyId = A.AgencyID " +
//				"WHERE A.StateId = " + StateId + " " +
//				"AND LOC.ProgramId = '" + ProgramId + "' " +
//				"AND APFW.FormId IN ('46', '388') " +
//				"AND APFW.ProgramId <> 'FSP.46' " +
//				"AND '" + CYMonthStart + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " +
//				"AND '" + CYMonthEnd + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " + 
//				"AND '" + CYMonthStart + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
//				"AND '" + CYMonthEnd + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " + 
//				"GROUP BY LOC.LetterOfCreditNumber " +
//				"ORDER BY Count DESC";
//
//			SqlDataReader dr = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
//
//			if (dr.HasRows)
//			{
//				dr.Read();
//				return dr[0].ToString();
//			}
//			else
//				return "";
//		}

		protected override void GetTimeList() 
		{
			
//			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
//			string reportHeader = timeStr;
//			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
//
//			timeArray = new string[DataColumnNumber];
//			timeList = "";
//			for(int i=0;i<DataColumnNumber;i++){
//				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
//				timeList += timeArray[i] + "," ;
//			}
//
//			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() {
//			//this.LocationList = "0";
//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
//			this.LocationList = locationIn[0].ToString();
		}
	}
}