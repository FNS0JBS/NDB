/* WIC PROGRAM: TOTAL PARTICIPATION
 * JB 03/28/2007
 */
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbWIFYPART : NdbReport
	{

		int timeNumber;
		string sqlStatement;
		string reportTimeType;
		string reportTime;
		bool pre = true;
		//Variable used by getTrend() function 
		protected int timeType;
		int tracking_loop;
		int next_state;
		int sheetrow_count;
		double sum_col1=0.00;
		double sum_col2=0.00;
		double sum_col3=0.00;
		double sum_col4=0.00;
		double sum_col5=0.00;
		int k;
		int col1_making_it_null;
		int col2_making_it_null;
		int col3_making_it_null;
		int col4_making_it_null;
		int col5_making_it_null;

		string timeList;
		protected string[] timeArray;
				
		SAWorksheet sheet;	
		int worksheetCount;

		public NdbWIFYPART() 
		{
			this.ReportName = "WIFYPART";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			int reportTimeYear;
			int reportCYMonth=0;
			string projectStr = this.ProjectIn;

			if(reportTime.Length == 4) 
			{
				reportTimeYear = Int32.Parse(reportTime);
				reportCYMonth = reportTimeYear;
				reportTimeType = "Y";
			}

			//-----------------------------------
			//CER 1745
			if (TimeIn != "")
			{
				if (int.Parse(TimeIn.Substring(4, 2)) >= 9)
					reportTime = (int.Parse(TimeIn.Substring(0, 4))).ToString();
				else
					reportTime = (int.Parse(TimeIn.Substring(0, 4)) - 1).ToString();

				reportTimeYear = Int32.Parse(reportTime);
				reportCYMonth = reportTimeYear;
				reportTimeType = "Y";
			}
			//-----------------------------------

			timeNumber = 6;
			timeList = "";
			timeArray = new string[timeNumber];
			for(int i=0;i<timeNumber;i++)
			{
				switch(reportTimeType) 
				{
					case "Y":
						timeArray[i] = (reportCYMonth-timeNumber+i+1).ToString();
						break;
					case "Q":
						timeArray[i] = (Int32.Parse(reportTime.Substring(0,4))-timeNumber+i+1).ToString()+reportTime.Substring(4,2);
						break;
					case "M":
						timeArray[i] = ((reportCYMonth/100-timeNumber+i+1)*100+reportCYMonth%100).ToString();
						break;
				}
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/wifypart.xlsx",false);
		
			//string locationStr = "0";

			//Calling State DataSet for SC8
			DataSet dataSR1 = getReportData("STATE");
			
			//Calling US-Total DataSet for SC8
			DataSet dataSR2 = getReportData("US");

			//Calling State DataSet for SS8
			DataSet dataSR3 = getTrend( 0, true, false ); 

			//Calling US-Total DataSet for SS8
			DataSet dataSR4 = getTrend( 0, false, false );

			DataSet st2 = new DataSet();		//store Substate Name
			string tt2 ="select Substateid, Name from TSubstate"; //fetch SubstateId and name
			st2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, tt2);


			worksheetCount++;
			sheet = createOneSheet();
			//Nameing the Sheet
			sheet.Name = "Part";
						
			//sheet.Cells[1,1].Value= "WIC PROGRAM: TOTAL PARTICIPATION";
			sheet.Cells[2,1].Value= "(Data as of "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("m") +", " +DateTimeConversion.UTCConversion.ConvertUTCToEST().Year + ")";
			//sheet.Cells[3,1].Value= "State / Indian Tribe";
			sheet.Cells[3,2].Value= "FY "+timeList.Substring(5,4);
			sheet.Cells[3,3].Value= "FY "+timeList.Substring(10,4);
			sheet.Cells[3,4].Value= "FY "+timeList.Substring(15,4);
			sheet.Cells[3,5].Value= "FY "+timeList.Substring(20,4);
			sheet.Cells[3,6].Value= "FY "+timeList.Substring(25,4);
			if(!pre)
				sheet.Cells[4,6].Value = null;

		
			// looping through SS8 dataset having all substates and state
			for (int i=0; i<dataSR3.Tables[0].Rows.Count;i++)
			{
				//for last record in dataset
				if ( i==(dataSR3.Tables[0].Rows.Count-1))
				{
					string last_record = Convert.ToString(dataSR3.Tables[0].Rows[i][0]);

					//if(tracking_loop>0) CER 1458
					//{
						//sheet.Cells[8+i+1+next_state,1].Value = dataSR3.Tables[0].Rows[i][0];
						//8
						sheet.Cells[5+i+next_state,2].Value = dataSR3.Tables[0].Rows[i][1];
						sheet.Cells[5+i+next_state,3].Value = dataSR3.Tables[0].Rows[i][2];
						sheet.Cells[5+i+next_state,4].Value = dataSR3.Tables[0].Rows[i][3];
						sheet.Cells[5+i+next_state,5].Value = dataSR3.Tables[0].Rows[i][4];
						sheet.Cells[5+i+next_state,6].Value = dataSR3.Tables[0].Rows[i][5];
						
						//8
						string ColValue = dataSR3.Tables[0].Rows[i][0].ToString().Substring(0,7);			
						int ColV = Convert.ToInt32(ColValue);
						//No substate name change
						//int le = ColValue.Length - 11;
						//sheet.Cells[shindex, +1].Value ="  " + ColValue.Substring(11,le);	//substate name
						//sheet.Cells[shindex, 1].Value = "  " + System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToTitleCase(ColValue.Substring(11).ToLower());
						for(int j =0; j< st2.Tables[0].Rows.Count; j++)
							if(ColV == Convert.ToInt32(st2.Tables[0].Rows[j][st2.Tables[0].Columns[0]].ToString()))
							{
								sheet.Cells[5+i+next_state, 1].Value = st2.Tables[0].Rows[j][st2.Tables[0].Columns[1]];	//for testing 7 digit
								break;
							}

							else 
								sheet.Cells[5+i+next_state, 1].Value = ColV;
						
						//sheet.Cells[5+i+1+next_state,1].Value
						//sheet.Cells[5+i+1+next_state,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToTitleCase(last_substate_name.ToLower());
					//}
					//else
					//{
					//	string state_name = "Select name from Tstate where shortname ='" + last_record.Substring(8,2)+"'";
					//	DataSet dstate_name = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, state_name);
						//8
					//	sheet.Cells[5+i+next_state,1].Value = dstate_name.Tables[0].Rows[0][0];
					//	if(dstate_name.Tables[0].Rows[0][0].ToString().Equals("Outlying Areas"))
					//		sheet.Cells.set_RowHeight(5+i+next_state, 0);
					//}
					
				}


				// for all other records in dataset except last record
				if (i < (dataSR3.Tables[0].Rows.Count-1))
				{
					// Getting the name for comparing
					string firstVal = Convert.ToString(dataSR3.Tables[0].Rows[i][0]);
					string SecondVal = Convert.ToString(dataSR3.Tables[0].Rows[i+1][0]);
							
					// If State is same as of State in next record
                    if(firstVal.Substring(8,2)==SecondVal.Substring(8,2))
					{
						tracking_loop++;
						sheetrow_count++;
						
						// Data from SS8 with substates data
						//8
						string ColValue = dataSR3.Tables[0].Rows[i][0].ToString().Substring(0,7);				
						int ColV = Convert.ToInt32(ColValue);
						
						for(int j =0; j< st2.Tables[0].Rows.Count; j++)
							if(ColV == Convert.ToInt32(st2.Tables[0].Rows[j][st2.Tables[0].Columns[0]].ToString()))
							{
								sheet.Cells[5+i+1+next_state, 1].Value ="  " + st2.Tables[0].Rows[j][st2.Tables[0].Columns[1]];	//for testing 7 digit
								break;
							}

							else 
								sheet.Cells[5+i+1+next_state, 1].Value = ColV;
						if(firstVal.Substring(8,2).Equals("DC"))
							sheet.Cells.set_RowHeight(5+i+1+next_state, 0);
						
							
						sheet.Cells[5+i+1+next_state,2].Value = dataSR3.Tables[0].Rows[i][1];
						sheet.Cells[5+i+1+next_state,3].Value = dataSR3.Tables[0].Rows[i][2];
						sheet.Cells[5+i+1+next_state,4].Value = dataSR3.Tables[0].Rows[i][3];
						sheet.Cells[5+i+1+next_state,5].Value = dataSR3.Tables[0].Rows[i][4];
						sheet.Cells[5+i+1+next_state,6].Value = dataSR3.Tables[0].Rows[i][5];

						//Calculating sum for state
					
						if(tracking_loop==1)
						{
							//Checking for Null Value
							if (dataSR3.Tables[0].Rows[i][1].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][1]= 0;
								
							}
							if ( dataSR3.Tables[0].Rows[i+1][1].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][1]= 0;
								col1_making_it_null++;
							}

							if (dataSR3.Tables[0].Rows[i][2].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][2]= 0;
								
							}
							if ( dataSR3.Tables[0].Rows[i+1][2].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][2]= 0;
								col2_making_it_null++;
							}



							if (dataSR3.Tables[0].Rows[i][3].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][3]= 0;
								
							}
							if ( dataSR3.Tables[0].Rows[i+1][3].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][3]= 0;
								col3_making_it_null++;
							}

							if (dataSR3.Tables[0].Rows[i][4].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][4]= 0;
								
							}
							if ( dataSR3.Tables[0].Rows[i+1][4].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][4]= 0;
								col4_making_it_null++;
							}

							if (dataSR3.Tables[0].Rows[i][5].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][5]= 0;
								
							}
							if ( dataSR3.Tables[0].Rows[i+1][5].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][5]= 0;
								col5_making_it_null++;
							}
						
							sum_col1 = Convert.ToDouble(dataSR3.Tables[0].Rows[i][1]);
							sum_col1 = Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][1]) + sum_col1;
							//
							sheet.Cells[5+i+next_state,2].Value = sum_col1;

							sum_col2 = Convert.ToDouble(dataSR3.Tables[0].Rows[i][2]);
							sum_col2 = Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][2]) + sum_col2;
							//8
							sheet.Cells[5+i+next_state,3].Value = sum_col2;

							sum_col3 = Convert.ToDouble(dataSR3.Tables[0].Rows[i][3]);
							sum_col3 = Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][3]) + sum_col3;
							//8
							sheet.Cells[5+i+next_state,4].Value = sum_col3;

							sum_col4 = Convert.ToDouble(dataSR3.Tables[0].Rows[i][4]);
							sum_col4 = Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][4]) + sum_col4;
							//8
							sheet.Cells[5+i+next_state,5].Value = sum_col4;

							sum_col5 = Convert.ToDouble(dataSR3.Tables[0].Rows[i][5]);
							sum_col5 = Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][5]) + sum_col5;
							//8
							sheet.Cells[5+i+next_state,6].Value = sum_col5;
							//saving value of i into k in order to use it to write total for state 
							k=i;
							
						}
						else
						{
							//Calculating Sum
							//Checking for Null Value
							if (dataSR3.Tables[0].Rows[i][1].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][1]= 0;
								//sheet.Cells[8+i+1+next_state,2].Value ="Test";
							}
							if ( dataSR3.Tables[0].Rows[i+1][1].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][1]= 0;
								col1_making_it_null++;
								
                            }
							
							if (dataSR3.Tables[0].Rows[i][2].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][2]= 0;
								//sheet.Cells[8+i+1+next_state,2].Value ="Test";
							}
							if ( dataSR3.Tables[0].Rows[i+1][2].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][2]= 0;
								col2_making_it_null++;
								
							}

							if (dataSR3.Tables[0].Rows[i][3].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][3]= 0;
								//sheet.Cells[8+i+1+next_state,2].Value ="Test";
							}
							if ( dataSR3.Tables[0].Rows[i+1][3].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][3]= 0;
								col3_making_it_null++;
								
							}

							if (dataSR3.Tables[0].Rows[i][4].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][4]= 0;
								//sheet.Cells[8+i+1+next_state,2].Value ="Test";
							}
							if ( dataSR3.Tables[0].Rows[i+1][4].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][4]= 0;
								col4_making_it_null++;
								
							}

							if (dataSR3.Tables[0].Rows[i][5].Equals(DBNull.Value)) 
							{							
								dataSR3.Tables[0].Rows[i][5]= 0;
								//sheet.Cells[8+i+1+next_state,2].Value ="Test";
							}
							if ( dataSR3.Tables[0].Rows[i+1][5].Equals(DBNull.Value))
							{
								dataSR3.Tables[0].Rows[i+1][5]= 0;
								col5_making_it_null++;
								
							}

							sum_col1= sum_col1 + Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][1]);
							//8
							sheet.Cells[5+k+next_state,2].Value = sum_col1;

							sum_col2= sum_col2 + Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][2]);
							//8
							sheet.Cells[5+k+next_state,3].Value = sum_col2;

							sum_col3= sum_col3 + Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][3]);
							//8
							sheet.Cells[5+k+next_state,4].Value = sum_col3;

							sum_col4= sum_col4 + Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][4]);
							//8
							sheet.Cells[5+k+next_state,5].Value = sum_col4;

							sum_col5= sum_col5 + Convert.ToDouble(dataSR3.Tables[0].Rows[i+1][5]);
							//8
							sheet.Cells[5+k+next_state,6].Value = sum_col5;
						}


						if(tracking_loop==1)
						{

							string state_name = "Select name from Tstate where shortname ='" + firstVal.Substring(8,2)+"'";
							DataSet dstate_name = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, state_name);
							//8
							sheet.Cells[5+i+next_state,1].Value = dstate_name.Tables[0].Rows[0][0];
							sheet.Cells[5+i+next_state, 2].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
							sheet.Cells[5+i+next_state, 3].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
							sheet.Cells[5+i+next_state, 4].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
							sheet.Cells[5+i+next_state, 5].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
							sheet.Cells[5+i+next_state, 6].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
						}
					}
						// for state different from the next one is dataset
					else
					{
						//sheet.Cells[8+i+next_state,1].Value = dataSR3.Tables[0].Rows[i][0];
						if(tracking_loop == 0)
						{
							string state_name = "Select name from Tstate where shortname ='" + firstVal.Substring(8,2)+"'";
							DataSet dstate_name = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, state_name);
							//8
							sheet.Cells[5+i+next_state,1].Value = dstate_name.Tables[0].Rows[0][0];
							sheet.Cells[5+i+next_state,2].Value = dataSR3.Tables[0].Rows[i][1];
							sheet.Cells[5+i+next_state,3].Value = dataSR3.Tables[0].Rows[i][2];
							sheet.Cells[5+i+next_state,4].Value = dataSR3.Tables[0].Rows[i][3];
							sheet.Cells[5+i+next_state,5].Value = dataSR3.Tables[0].Rows[i][4];
							sheet.Cells[5+i+next_state,6].Value = dataSR3.Tables[0].Rows[i][5];

						}
						if(tracking_loop>0)
						{
							//8
							sheet.Cells[5+i+1+next_state,1].Value = dataSR3.Tables[0].Rows[i][0];
							sheet.Cells[5+i+1+next_state,2].Value = dataSR3.Tables[0].Rows[i][1];
							sheet.Cells[5+i+1+next_state,3].Value = dataSR3.Tables[0].Rows[i][2];
							sheet.Cells[5+i+1+next_state,4].Value = dataSR3.Tables[0].Rows[i][3];
							sheet.Cells[5+i+1+next_state,5].Value = dataSR3.Tables[0].Rows[i][4];
							sheet.Cells[5+i+1+next_state,6].Value = dataSR3.Tables[0].Rows[i][5];
							//8
							string ColValue = dataSR3.Tables[0].Rows[i][0].ToString().Substring(0,7);
							int ColV = Convert.ToInt32(ColValue);
						
							for(int j =0; j< st2.Tables[0].Rows.Count; j++)
								if(ColV == Convert.ToInt32(st2.Tables[0].Rows[j][st2.Tables[0].Columns[0]].ToString()))
								{
									sheet.Cells[5+i+1+next_state, 1].Value ="  " + st2.Tables[0].Rows[j][st2.Tables[0].Columns[1]];	//for testing 7 digit
									break;
								}

								else
									sheet.Cells[5+i+1+next_state, 1].Value = ColV;
							if(firstVal.Substring(8,2).Equals("DC"))
								sheet.Cells.set_RowHeight(5+i+1+next_state, 0);
								
							//	sheet.Cells[5+i+1+next_state,1].Value
							//sheet.Cells[5+i+1+next_state,1].Value = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToTitleCase(substate_name2.ToLower());
							sheetrow_count++;
							tracking_loop = 0;
							next_state++;
						}
						else
						{

						}
					}
				}
				//col5_making_it_null = 0;
			}//Closing for loop
			
			sheet.Cells[1,1].Format.Font.Bold = 1;
            sheet.Cells[2,1].Format.Font.Bold = 1;

			// Making all zeros in the sheet appear Null
			//8
			for (int R=5;R<(dataSR1.Tables[0].Rows.Count+ dataSR3.Tables[0].Rows.Count);R++)
			{
				for (int C =2;C<7;C++)
				{
					
					if(sheet.Cells[R,C].Value.ToString() == "0")
					{
						sheet.Cells[R,C].Value = "--";
					}
				}
			}

			//Displaying the SUM in the last line of sheet
			for ( int sumcol=1; sumcol<7;sumcol++)
			{
				//9
				sheet.Cells[6+sheetrow_count + 55,1].Value = "TOTAL";
				sheet.Cells[6+sheetrow_count + 55,1].Format.Font.Bold = 1;
				
				//Center the content of the Cell e.g "TOTAL" in the last line of first column
				sheet.Cells[6+sheetrow_count + 55,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					
				sheet.Cells[6+sheetrow_count + 55,sumcol+1].Value = dataSR4.Tables[0].Rows[0][sumcol];
				sheet.Cells[6+sheetrow_count + 55,sumcol+1].Format.Font.Bold = 1;
			}

			
			//
			//7 for 5
			//9 for 6
			// In sheetrow_count + 55+1+2 2 is for having border in 2 additional rows
			// border_row=1;
			for ( int border_row=4; border_row<6+sheetrow_count+55+1+1; border_row++)
			{
				for (int border_Col =1;border_Col<7;border_Col++)
				{
					sheet.Cells[border_row,border_Col].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgThin);
				}
			}

			//sheet.Cells[6+sheetrow_count+55+1,1].Value = "Test";
		    
			//Comment the worksheet at the bottom
			sheet.Cells.MergeCells(62+sheetrow_count,1,1,6);
			sheet.Cells[62+sheetrow_count,1].Format.WrapText =1;
			sheet.Cells.set_RowHeight(62+sheetrow_count,36);
			sheet.Cells[62+sheetrow_count,1].Value = "WIC is the common abbreviation for Special Supplemental Nutrition Program for Women, Infants and Children. Participation data are 12-month averages.  The sum of the substates may not add to the state total due to rounding. Data are subject to revision.";
			
		
		//SetFooter();
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized For Relese.";
			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			sheet.PageSetup.CenterFooter= FOOTER_CENTER;
		
		return xlApp;
	}

		private DataSet getReportData(string locationType)
		{
			// sql statement template
			string sqlStatementTemplate = @"
				SELECT NN.LocationId, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitLocationString('$LOCATION$')
				) NN ON MM.LocationId = NN.LocationId
				GROUP BY NN.LocationId
			";
			// build column list sub-sql statement
			string sqlColumn = "";
			for(int i=1;i<timeNumber;i++)
			{
				//sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", ";
				sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
				sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) END T"+timeArray[i]+", ";
				sqlColumn += "CASE WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
				sqlColumn +=	 " WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [EFT"+timeArray[i]+"],";
			}
			sqlColumn = sqlColumn.EndsWith(",")?sqlColumn.Substring(0,sqlColumn.Length-1):sqlColumn;
			sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$","48755");
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			string locationList = "";
			if(locationType == "STATE")
			{
				string stateList = "";
				string sqlStateList = "SELECT * FROM TState S WHERE (RegionId <> -1) OR (RegionId = -1 AND StateId IN ('80','81','82','85'))";
				DataSet stateListDS = SCReport.executeSQLDataSet(sqlStateList);
				foreach ( DataRow row in stateListDS.Tables[0].Rows)
				{
					stateList += row["StateId"] +",";
				}
				locationList = stateList.Remove(stateList.LastIndexOf(","),1);
			}
			else
			{
				locationList = "0";
			}
			sqlStatement = sqlStatement.Replace("$LOCATION$",locationList);
			if(locationType == "STATE")
			{
				sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
			}
			else
			{
				sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
			}
			NdbQuery ndbQuery = new NdbQuery("Preload", "48755", this.timeList, locationList);
			sqlStatement = ndbQuery.Sql + sqlStatement;
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);
			return ds;
			//return executeSQLDataSet(sqlStatement);
		}

		

		private DataSet getTrend( int regionId, bool detail, bool reorder ) 
		{

			NdbQuery ndbQuery = new NdbQuery("Preload", "48755",this.timeList, regionId.ToString ());
			StringBuilder sql;
			if (detail)
			{
				sql = new StringBuilder(ndbQuery.GenerateSqlSS());
				if (reorder)
					sql.Append(@" 
					SELECT TA.AgencyId + (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) ELSE '' END) + ' ' + CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN LTRIM(TA.Shortname) ELSE UPPER(TA.Name) END Name");
				else
					sql.Append(@" 
					SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+ (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");
			}
			else
				sql = new StringBuilder(ndbQuery.Sql + @"
				SELECT MM.LocationId"); 

			for ( int i=2 ; i <=6; i++)
				sql.Append(@", SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$  THEN CellValue ELSE NULL END) ");
			for (int i=2; i <=6; i++)
				sql.Append(@", CASE WHEN SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$ THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' "
					+ @"	 WHEN SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$ THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' "
					+ @"ELSE '' END");

			if (reorder)
				sql.Append(@", CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN 1 ELSE 0 END SortOrder ");
			sql.Append(@"
				FROM  @MeasureTime MM  ");

			if (detail)
				if (reorder)
					sql.Append ( @"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY SortOrder, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
				else
					sql.Append ( @"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
			else
				sql.Append ( @"GROUP BY MM.LocationId");

			sql.Replace("$ELEMENTLIST$", "48755");

			string[] tmpStr = this.timeList.Split(new Char[] {','});
			if (reportTimeType == "Y")
				for ( int i = 2; i <= 6; i++ )
					sql.Replace("$COMPARETIME"+i.ToString()+ "$", "FiscalYear = " + tmpStr[i-1]);
			else if (reportTimeType == "M")
				for ( int i = 2; i <= 6; i++ )
					sql.Replace("$COMPARETIME"+i.ToString()+ "$", "TimeId = " + tmpStr[i-1]);
			else 
				for ( int i = 2; i <= 6; i++ ) 
				{
					string tmpString= "FiscalYear = " + tmpStr[i-1].Substring(0, 4) + " AND FiscalQuarter = " + tmpStr[i-1].Substring(5,1);
					sql.Replace("$COMPARETIME"+i.ToString()+ "$", tmpString);
				}
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			//ds.Tables[0].Rows[0][0].Equals(DBNull.Value);
			return ds;
			//return sql.ToString();
		}

		private void secondSheetfooter()
		{
			xlApp.Worksheets[2].PageSetup.LeftFooter = FOOTER_LEFT;
			xlApp.Worksheets[2].PageSetup.CenterFooter = FOOTER_CENTER;
			xlApp.Worksheets[2].PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");				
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
				default: return ""; 
			}
		}

		private SAWorksheet createOneSheet()
		{
			if ( worksheetCount > 1)
				//xlApp.Worksheets[worksheetCount-1].Copy();
				xlApp.Worksheets[1].Copy();

			SAWorksheet sheet = xlApp.Worksheets[worksheetCount];
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized For Relese.";
			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			sheet.PageSetup.CenterFooter= FOOTER_CENTER;

			sheet.ShowGridlines = 0;
			for ( int rowClear = 8; rowClear<250; rowClear++)
			{
				for ( int colClear = 1; colClear<10; colClear++)
				{
					sheet.Cells[rowClear,colClear].Value = "";
				}
			}
			//sheet.Name = SheetName;
			if (worksheetCount > 1)
				sheet.PageSetup.SetPrintTitleRows(1,7);
			return sheet;
		
		}



		protected override void GetTimeList() {
				
			string datenow = System.DateTime.Today.Date.ToString("yyyyMMdd");
			int newyear = Convert.ToInt32(datenow.Substring(4,4));
			if(newyear > 1125)	//on November 26th show new year
				reportTime = datenow.Substring(0,4);
			else
				reportTime = (Convert.ToInt32(datenow.Substring(0,4))-1).ToString();
			if(newyear > 0331&&newyear<1001)	//for preliminary
				pre = false;
		}


		protected override void GetLocationList() {
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}