/* WIC PROGRAM: TOTAL PARTICIPATION(Latest)
 * JB 02/21/2007
 * */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{
	public class NdbWILATEST : NdbSS
	{
		DataSet dsTable = new DataSet();	//store Substate data
		DataSet dsTable2 = new DataSet();	//store US data
		DataSet st = new DataSet();			//store State Name
		DataSet st2 = new DataSet();		//store Substate Name
		//Ndbsubs test = new Ndbsubs();		//use hashtable
				
		public NdbWILATEST()
		{
			this.reportId = "WILATEST";
		}
		
		public override void setDataSource()
		{
			dsTable = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend2(0,true));
			dsTable2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend2(0,false));
			
			string tt ="select Name, Shortname from TState"; //fetch state name and shortname
			st = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, tt);
			string tt2 ="select Substateid, Name from TSubstate"; //fetch SubstateId and name
			st2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, tt2);

			xlw.set_DataSource("TIME",10, "      (Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("m")+ ", " +  DateTimeConversion.UTCConversion.ConvertUTCToEST().Year +  ")");
			
			setTrendColumn2();
			return;
		}

		
		protected override void GetTimeList() 
		{
			string timeStr;
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			timeStr = timeIn[0];
			string[] tmpStr = new string[6];
			int cyMonth = Convert.ToInt32(timeStr);
			tmpStr[0] = (cyMonth - 100).ToString();
			if(((cyMonth-1)%100)==0)
				tmpStr[1] = (cyMonth - 89).ToString();
			else
				tmpStr[1] = (cyMonth - 1).ToString();
			tmpStr[2] = timeStr;
			this.TimeList = tmpStr[0] + "," + tmpStr[1] + "," + tmpStr[2]+ "," + tmpStr[0] + "," + tmpStr[1] + "," + tmpStr[2];
			
			return;
		}

		public override void outputReport() 
		{
			dsTable2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend2(0,false));	
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			SAWorksheet sheet = xlApp.Worksheets[1];
			int stindex =0;		//point to state name			
			int shindex =7;		//point to sheet row
			int rct = dsTable.Tables[0].Rows.Count; //dataset total row number
			int rowIndex =0;	//point to dataset row 
			bool last = false;	//last dataset row
			while ((rowIndex < rct)&&(!last))
			{
				if (rowIndex==rct-1)	//last row
				{
					string sa = st.Tables[0].Rows[stindex][st.Tables[0].Columns[0]].ToString();
					sheet.Cells[shindex, 1].Value = sa;
					
					for(int colIndex = 1;colIndex <4;colIndex++)
					{
						if(dsTable.Tables[0].Rows[rowIndex][dsTable.Tables[0].Columns[colIndex]] != DBNull.Value)
						{
							double ColValue = Convert.ToInt32(dsTable.Tables[0].Rows[rowIndex][dsTable.Tables[0].Columns[colIndex]]);
							sheet.Cells[shindex, colIndex+1].Value = ColValue;
						}
						else
							sheet.Cells[shindex, colIndex+1].Value = "--";

					}
					if (sheet.Cells[shindex, 2].Value.ToString().Equals("--"))	//if no data in element
					{
						sheet.Cells[shindex, 6].Value="--";
					}
                    else if (!sheet.Cells[shindex, 4].Value.ToString().Equals("--") && !(Convert.ToDouble(sheet.Cells[shindex, 2].Value)).Equals(0.0))

					{
                        sheet.Cells[shindex, 6].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 2].Value)) / Convert.ToDouble(sheet.Cells[shindex, 2].Value);
					}
					if (sheet.Cells[shindex, 3].Value.ToString().Equals("--"))
					{
						sheet.Cells[shindex, 5].Value="--";
					}
                    else if (!sheet.Cells[shindex, 4].Value.ToString().Equals("--") && !(Convert.ToDouble(sheet.Cells[shindex, 3].Value)).Equals(0.0))	
					{
                        sheet.Cells[shindex, 5].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 3].Value)) / Convert.ToDouble(sheet.Cells[shindex, 3].Value);
					}
					if (sheet.Cells[shindex, 4].Value.ToString().Equals("--"))
					{
						sheet.Cells[shindex, 5].Value="--";
						sheet.Cells[shindex, 6].Value="--";
					}
					last =true;
					
					if(sa.Equals("Outlying Areas"))
						sheet.Cells[shindex, 1].Value = "Northern Marianas";
					shindex++;

				}
				else
				{
					string Col1Value = dsTable.Tables[0].Rows[rowIndex][dsTable.Tables[0].Columns[0]].ToString();
					string cs = Col1Value.Substring(8,2);
					string Col2Value = dsTable.Tables[0].Rows[rowIndex+1][dsTable.Tables[0].Columns[0]].ToString();
					string cs2 = Col2Value.Substring(8,2);
					if (cs.Equals(st.Tables[0].Rows[stindex][st.Tables[0].Columns[1]].ToString())&&(!cs.Equals(cs2)))	//compare with next row
					{
						string sa = st.Tables[0].Rows[stindex][st.Tables[0].Columns[0]].ToString();	//state name
						sheet.Cells[shindex, 1].Value = sa;
						for(int colIndex = 1; colIndex < 4; colIndex++)
						{
							if (dsTable.Tables[0].Rows[rowIndex][dsTable.Tables[0].Columns[colIndex]] != DBNull.Value)
							{
								double ColValue = Convert.ToDouble(dsTable.Tables[0].Rows[rowIndex][dsTable.Tables[0].Columns[colIndex]]);	//data
								sheet.Cells[shindex, colIndex+1].Value = ColValue;
							}
							else
							{
								sheet.Cells[shindex, colIndex+1].Value = "--";
							}
						}
						if (sheet.Cells[shindex, 2].Value.ToString().Equals("--"))	//if no data in element
						{
							sheet.Cells[shindex, 6].Value="--";
						}
                        else if (!sheet.Cells[shindex, 4].Value.ToString().Equals("--") && !(Convert.ToDouble(sheet.Cells[shindex, 2].Value).Equals(0.0)))

						{
                            sheet.Cells[shindex, 6].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 2].Value)) / Convert.ToDouble(sheet.Cells[shindex, 2].Value);
						}
						if (sheet.Cells[shindex, 3].Value.ToString().Equals("--"))
						{
							sheet.Cells[shindex, 5].Value="--";
						}
                        else if (!sheet.Cells[shindex, 4].Value.ToString().Equals("--") && !(Convert.ToDouble(sheet.Cells[shindex, 3].Value)).Equals(0.0))	
						{
                            sheet.Cells[shindex, 5].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 3].Value)) / Convert.ToDouble(sheet.Cells[shindex, 3].Value);
						}
						if (sheet.Cells[shindex, 4].Value.ToString().Equals("--"))
						{
							sheet.Cells[shindex, 5].Value="--";
							sheet.Cells[shindex, 6].Value="--";
						}
						
						stindex++;
						shindex++;
						rowIndex++;
					}
					else	//there is substate agency 
					{	
						while(!cs.Equals(st.Tables[0].Rows[stindex][st.Tables[0].Columns[1]].ToString()))
							stindex++;		//skip the no existing state
						int shindext = shindex;	//keep state row index
						sheet.Cells[shindext,2].Value =0.0;	//reset the state data
						sheet.Cells[shindext,3].Value =0.0;
						sheet.Cells[shindext,4].Value =0.0;
						while(cs.Equals(st.Tables[0].Rows[stindex][st.Tables[0].Columns[1]].ToString()))	//more substate
						{
							shindex++;
							string ColValue = dsTable.Tables[0].Rows[rowIndex][dsTable.Tables[0].Columns[0]].ToString().Substring(0,7); //SubstateID
							int ColV = Convert.ToInt32(ColValue);
							//No substate name change
							//int le = ColValue.Length - 11;
							//sheet.Cells[shindex, +1].Value ="  " + ColValue.Substring(11,le);	//substate name
							//sheet.Cells[shindex, 1].Value = "  " + System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToTitleCase(ColValue.Substring(11).ToLower());
							for(int i =0; i< st2.Tables[0].Rows.Count; i++)
								if(ColV == Convert.ToInt32(st2.Tables[0].Rows[i][st2.Tables[0].Columns[0]].ToString()))
								{
									sheet.Cells[shindex, 1].Value ="  " + st2.Tables[0].Rows[i][st2.Tables[0].Columns[1]];	//for testing 7 digit
									break;
								}

								else 
									sheet.Cells[shindex, 1].Value = ColValue;
							//sheet.Cells[shindex, +1].Value ="  " + (string)test.SName(ColValue.Substring(0,7)); //change substate name
							
							for(int colIndex = 1; colIndex < 4; colIndex++)	//substate data
							{
								double sr;	//substate data
								if (dsTable.Tables[0].Rows[rowIndex][colIndex].ToString().Equals(""))
									sr =0;
								else
									sr=Convert.ToInt32(dsTable.Tables[0].Rows[rowIndex][colIndex]);
								sheet.Cells[shindex, colIndex+1].Value = sr;
                                sheet.Cells[shindext, colIndex + 1].Value = Convert.ToDouble(sheet.Cells[shindext, colIndex + 1].Value) + sr; //add to state value
								}
                            if ((Convert.ToDouble(sheet.Cells[shindex, 2].Value)).Equals(0.0))
							{
								sheet.Cells[shindex, 2].Value="--";
								sheet.Cells[shindex, 6].Value="--";
							}
							else 
							{
                                sheet.Cells[shindex, 6].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 2].Value)) / Convert.ToDouble(sheet.Cells[shindex, 2].Value);
							}
                            if ((Convert.ToDouble(sheet.Cells[shindex, 3].Value).Equals(0.0)))
							{
								sheet.Cells[shindex, 3].Value="--";
								sheet.Cells[shindex, 5].Value="--";
							}
							else 	
							{
                                sheet.Cells[shindex, 5].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 3].Value)) / Convert.ToDouble(sheet.Cells[shindex, 3].Value);
							}
                            if ((Convert.ToDouble(sheet.Cells[shindex, 4].Value)).Equals(0.0))
							{
								sheet.Cells[shindex, 4].Value="--";
								sheet.Cells[shindex, 5].Value="--";
								sheet.Cells[shindex, 6].Value="--";
							}
							if(rowIndex < rct-1)	//not last row
							{
								rowIndex++;
								Col1Value = dsTable.Tables[0].Rows[rowIndex][dsTable.Tables[0].Columns[0]].ToString();
								cs = Col1Value.Substring(8,2);
							}
							else 
							{
								last = true;
								break;
							}
						}	//end of While
						//Cal. state data
						sheet.Cells[shindext, 1].Value =st.Tables[0].Rows[stindex][st.Tables[0].Columns[0]].ToString();
						for ( int i =2; i < 7; i++)
							sheet.Cells[shindext, i].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
                        if (!(Convert.ToDouble(sheet.Cells[shindext, 2].Value)).Equals(0.0))
                            sheet.Cells[shindext, 6].Value = (Convert.ToDouble(sheet.Cells[shindext, 4].Value) - Convert.ToDouble(sheet.Cells[shindext, 2].Value)) / Convert.ToDouble(sheet.Cells[shindext, 2].Value);
						else
							sheet.Cells[shindext, 6].Value="--";

                        if (!(Convert.ToDouble(sheet.Cells[shindext, 3].Value)).Equals(0.0))
                            sheet.Cells[shindext, 5].Value = (Convert.ToDouble(sheet.Cells[shindext, 4].Value) - Convert.ToDouble(sheet.Cells[shindext, 3].Value)) / Convert.ToDouble(sheet.Cells[shindext, 3].Value);
						else
							sheet.Cells[shindext, 5].Value="--";
						stindex++;
						shindex++;
					}	//end of substate 
				}	//end of else 
			}	//end of While
			//set TOTAL value
			sheet.Cells[shindex, 1].Value ="    TOTAL";
			sheet.Cells[shindex,1].Format.Font.Bold =1;	//bold data
			sheet.Cells[shindex, 2].Value =(double)Convert.ToInt32(dsTable2.Tables[0].Rows[0][1]);
			sheet.Cells[shindex,2].Format.Font.Bold =1;
			if(dsTable2.Tables[0].Rows[0][2]!= DBNull.Value)
                sheet.Cells[shindex, 3].Value =(double)Convert.ToInt32(dsTable2.Tables[0].Rows[0][2]);
			else
				sheet.Cells[shindex, 3].Value = "--";
			sheet.Cells[shindex,3].Format.Font.Bold =1;
			if(dsTable2.Tables[0].Rows[0][3]!= DBNull.Value)
				sheet.Cells[shindex, 4].Value =(double)Convert.ToInt32(dsTable2.Tables[0].Rows[0][3]);
			else
				sheet.Cells[shindex, 4].Value = "--";
			sheet.Cells[shindex,4].Format.Font.Bold =1;
			if(!sheet.Cells[shindex, 2].Value.ToString().Equals("--")&&!sheet.Cells[shindex, 4].Value.ToString().Equals("--"))
                sheet.Cells[shindex, 6].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 2].Value)) / Convert.ToDouble(sheet.Cells[shindex, 2].Value);
			else
				sheet.Cells[shindex, 6].Value ="--";
			if(!sheet.Cells[shindex, 3].Value.ToString().Equals("--")&&!sheet.Cells[shindex, 4].Value.ToString().Equals("--"))
                sheet.Cells[shindex, 5].Value = (Convert.ToDouble(sheet.Cells[shindex, 4].Value) - Convert.ToDouble(sheet.Cells[shindex, 3].Value)) / Convert.ToDouble(sheet.Cells[shindex, 3].Value);
			else
				sheet.Cells[shindex, 5].Value ="--";
			sheet.Cells[shindex,5].Format.Font.Bold =1;
			sheet.Cells[shindex,6].Format.Font.Bold =1;
			shindex++;
			
			sheet.Cells.MergeCells(shindex,1,1,6);
			sheet.Cells[shindex,1].Format.WrapText =1;
			sheet.Cells.set_RowHeight(shindex,25);
			sheet.Cells[shindex,1].Value = "WIC is the common abbreviation for Special Supplemental Nutrition Program for Women, Infants and Children. Data are subject to revision.";
			//sheet.Cells[shindex,1].Value = sheet.Cells[500, 1].Value;		
			//sheet.Cells[500,1].ClearContents();
			sheet.Cells.set_ColumnWidth(8, 0);

			for (int i = 7; i < shindex+1; i++)	// draw border
				for (int j = 1; j < 7; j++)
				{
					sheet.Cells[i,j].Format.set_BorderColor(SACellBorderIndex.sabpOutline, sheet.Cells[4,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
					sheet.Cells[i,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, sheet.Cells[4,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				}
			sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
			formatDecimalElements();
		}

		protected override void formatElementCol(int elementIndex, string formatString){
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}

		public void setTrendColumn2() 
		{
			string[] column = this.TimeList.Split(new Char[] {','});
			for(int i = 0; i<3 ; i++)
			{
                string [] my = new DateTime(Convert.ToInt32(column[i].Substring(0,4)), Convert.ToInt32(column[i].Substring(4,2)),1).ToString("MMMM,yyyy").Split(new Char[] {','});	//get each time
				xlw.set_DataSource("COL"+(i*2+1).ToString(),1,my[0]);	//month
				xlw.set_DataSource("COL"+(i*2+2).ToString(),1,my[1]);	//year
			}
			xlw.set_DataSource("COL"+7.ToString(),1,new DateTime(Convert.ToInt32(column[1].Substring(0,4)), Convert.ToInt32(column[1].Substring(4,2)),1).ToString("MMM. yy"));
			xlw.set_DataSource("COL"+8.ToString(),1,new DateTime(Convert.ToInt32(column[0].Substring(0,4)), Convert.ToInt32(column[0].Substring(4,2)),1).ToString("MMM. yy"));
			xlw.set_DataSource("COL"+0.ToString(),1,(new DateTime(Convert.ToInt32(column[2].Substring(0,4)), Convert.ToInt32(column[2].Substring(4,2)),1).ToString("MMMM yyyy"))+ " vs:");
		} 

		public string getTrend2( int regionId, bool detail)
		{
			return getTrend2(regionId, detail, false);
		}

		public string getTrend2( int regionId, bool detail, bool reorder)	//hard code database and element
		{

			NdbQuery ndbQuery = new NdbQuery("Preload", "48755",this.TimeList, regionId.ToString ());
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

			for ( int i=1 ; i <=6; i++)
				sql.Append(@", SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$  THEN CellValue ELSE NULL END) ");
			for (int i=1; i <=6; i++)
				sql.Append(@", CASE WHEN SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$ THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' "
					+ @"	 WHEN SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$ THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' "
					+ @"ELSE '' END");

			if (reorder)
				sql.Append(@", TA.OrderId SortOrder ");
			sql.Append(@"
				FROM  @MeasureTime MM  ");

			if (detail)
				if (reorder)
					sql.Append ( @"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
				else
					sql.Append ( @"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
			else
				sql.Append ( @"GROUP BY MM.LocationId");

			sql.Replace("$ELEMENTLIST$", this.ElementList);

			string[] tmpStr = this.TimeList.Split(new Char[] {','});
			if (this.timeType == Y)
				for ( int i = 1; i <= 6; i++ )
					sql.Replace("$COMPARETIME"+i.ToString()+ "$", "FiscalYear = " + tmpStr[i-1]);
			else if (this.timeType == M)
				for ( int i = 1; i <= 6; i++ )
					sql.Replace("$COMPARETIME"+i.ToString()+ "$", "TimeId = " + tmpStr[i-1]);
			else 
				for ( int i = 1; i <= 6; i++ ) 
				{
					string tmpString= "FiscalYear = " + tmpStr[i-1].Substring(0, 4) + " AND FiscalQuarter = " + tmpStr[i-1].Substring(5,1);
					sql.Replace("$COMPARETIME"+i.ToString()+ "$", tmpString);
				}
			
			return sql.ToString();
		}

	}
}
