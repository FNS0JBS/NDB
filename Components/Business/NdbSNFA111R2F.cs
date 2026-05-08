/*
 * SNFA111R2F
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *

 * 
 */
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

namespace Ndb8.Business 
{


	public class NdbSNFA111R2F : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		
		string remarkContents = "";

		protected int sheetNumber;
		
		protected int cyMonth;
		bool ndata = false;		//if no data for selected criteria
	
		int it = 0;		//step count

		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN"};
		
		public NdbSNFA111R2F() 
		{
			this.ReportName = "SNFA111R2F";
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{
			//int timeStrYear;
			//string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			//timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));

			FYHeader = "FISCAL YEAR " + year ;
				
			xlApp = new SAExcelApplication();
			


			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA111R2F.xlsx", false);
		
			
			string location = this.LocationIn.Split(new Char[]{','})[0];
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			
			if (location == "X")
			{
				/******************************************
				 ALL - include States, Regions, and US
				*******************************************/
				//
				// Loop through each region and individual states within region
				//
				for(int j=1; j<8;j++)
				{
					xlApp.Worksheets[1].Copy();
				}
				for (int l = -8; l < -1; l++)
				{					
				ShowData(l.ToString(),cyMonth);			
				}
			
				ShowData("0",cyMonth);
			}
			
			
			else //if (Convert.ToInt32(location) < 0) 
			{
				/**********
				 Region/State
				***********/
                    xlApp.Worksheets[1].Copy();
					ShowData(location,cyMonth);
					ShowData("0",cyMonth);	//US total
			}			
			return xlApp;
		}

		
	
  // Retrieves count of results
		private DataSet GetPage(string location, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 

			SELECT Distinct A.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID 
			FROM TAgency A, TState S, TSubmission683A SB
			WHERE A.StateID = S.StateID
			AND A.agencyID = SB.agencyID
			AND SB.OnCYMonth = $CYMONTH$
			$LOCATION$");	

			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$","AND S.STATEID = " + location.ToString()); 
			else
				sql.Replace("$LOCATION$","AND S.REGIONID = " + location.ToString()); 
				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 



		private DataSet GetData(string location, int cyMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  (''+FC.Rownumber+Lower(FC.columnnumber)) Row,SD.cellvalue, R.regionId,  A.AgencyId, A.State, A.shortname,S.Note
			FROM Tsubmission683A S, TsubmissionData683A SD, Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sd.submissionID 
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND sd.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND fc.formID =sd.formid 
			AND A.AgencyId=S.AgencyId
			AND $LO$
			AND s.onCYmonth = $CM$
			AND s.revision = (Select MAX(revision)as Revision
			From TSubmission683A S 
			Where S.agencyId= A.agencyID
			and s.onCYmonth = $CM$
			and statusid ='P')
			and statusid ='P'
			ORDER BY S.AGENCYID,ROW
			");	
			 if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", "  R.RegionId = " + location.ToString());
			else
			sql.Replace("$LO$", "  ST.StateId = " + location.ToString());

			sql.Replace("$CM$", cyMonth.ToString());
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}    
   

		private DataSet GetReData(string location, int cymonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT(''+FC.Rownumber+Lower(FC.columnnumber)) Row,sum(SD.cellvalue) as sumof
			FROM Tsubmission683A S, TsubmissionData683A SD, Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sd.submissionID 
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND sd.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND fc.formID =sd.formid 
			AND A.AgencyId=S.AgencyId
			AND s.onCYmonth =$CM$
			$LO$
			AND s.revision = (Select MAX(revision)as Revision
			From TSubmission683A S 
			Where S.agencyId= A.agencyID
			and s.onCYmonth = $CM$
			and statusid ='P') and statusid ='P'
			Group by FC.RowNumber, FC.ColumnNumber");
			//
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " AND R.RegionId = '" + location.ToString()+"' ");
			
			sql.Replace("$CM$", cymonth.ToString());
			
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  



		//show data on pages
		private void ShowData(string location, int cymonth)
		{
			
			if(!ndata)	//if there is data
			{
				DataSet dsre;
				SAWorksheet sheet;
				sheet = createOneSheet();
			
				// Report Header
				sheet.Cells[3,2].Value = FYHeader;
				sheet.Cells[1,6].Value = reportDate;
				sheet.Cells[2,6].Value = reportTime;

				if(location.Equals("0"))	//US total
				{
					sheet.Cells[2,1].Value = "NATIONAL";
					sheet.Name = "US";
				}
				else
				{
					DataSet dspage,ds;
					
					dspage = GetPage(location,cyMonth);		//layout data 
					DataTable table1 = dspage.Tables[0];	
					int count = table1.Rows.Count;
					
					
					if(count ==0)
					{
						sheet.Cells[2, 1].Value = "No data!";
						sheet.Cells[2, 1].Format.Font.Color = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Black);


                        if (int.Parse(location) < 0)
                        {
                            sheet.Name = regionName[8 + Convert.ToInt32(location)];
                            sheet.Cells[2, 1].Value = "REGION:" + regionName[8 + Convert.ToInt32(location)];
                        }
                        else
                        {
                            sheet.Name = GetState(location);
                            sheet.Cells[2, 1].Value = "STATE:" + GetState(location);
                        }

                        //ndata = true;
						return;
					}


					ds = GetData(location, cymonth);	//state data
					DataTable table2 = ds.Tables[0];	//state data table

                    if (int.Parse(location) < 0)
                    {
                        sheet.Cells[2, 1].Value = "REGION:" + regionName[8 + Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
                        sheet.Name = regionName[8 + Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
                    }
                    else
                    {
                        sheet.Cells[2, 1].Value = "STATE:" + GetState(location);
                        sheet.Name = GetState(location);

                    }

                    //sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
                    //sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					
					for( int i =0; i < count; i++)		//loop page data
					{						
						table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[i].ItemArray.GetValue(0) + "'";
						sheet.Cells[5+it,1].Format = sheet.Cells[5,1].Format;
						sheet.Cells[5+it,1].Value = (string) table1.Rows[i].ItemArray.GetValue(0);		//agency ID			
						sheet.Cells[5+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(2);		//name
						DataView dv = table2.DefaultView;
                        FormatData(sheet);
						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);
							MapData(rw,cellvalue,sheet);


						///////
						///Remark Section
						//////	
						remarkContents = row[6].ToString().Replace("\r", "").Replace("\n", "").Trim();

						//dynamic expand lines when remark is longer 1 line can hold
 
						int remarkLength = 0;
						int lines = 0;
						double standardHeight;							
						standardHeight = sheet.Cells.StandardHeight;
						remarkLength = remarkContents.Length;
						lines = remarkLength /114 + 1;							
						sheet.Cells.set_RowHeight(22+it, lines * standardHeight);
																		
						sheet.Cells[22 + it, 2].Value = remarkContents;

						//-----------------------------------------

						}

                        if ((sheet.Cells[19 + it, 6].Value.ToString().Trim().Length > 0) && (Convert.ToDecimal(sheet.Cells[19 + it, 6].Value.ToString()) > 0))
                        {
                            sheet.Cells[21 + it, 2].Value = Convert.ToDecimal(sheet.Cells[20 + it, 6].Value.ToString()) / Convert.ToDecimal(sheet.Cells[19 + it, 6].Value.ToString());
                        }
                        else
                        {
                            sheet.Cells[21 + it, 2].Value = "";
                        }
                        it =it + 20;		//next state
						
					}
				

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}
				
				dsre = GetReData(location,cyMonth);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
                FormatData(sheet);

				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[1]);
					MapData(rw,cellvalue,sheet);

				}
					
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[5+it,1].Value = "NATIONAL TOTAL";
					sheet.Cells[5+it,2].Value = null;                    				
				}
				else
				{													
					sheet.Cells[5+it,1].Value = "REGIONAL TOTAL";
					sheet.Cells[5+it,2].Value = null;
				}

                if ((sheet.Cells[19 + it, 6].Value.ToString().Trim().Length > 0) && (Convert.ToDecimal(sheet.Cells[19 + it, 6].Value.ToString()) > 0))
                {
                    sheet.Cells[21 + it, 2].Value = Convert.ToDecimal(sheet.Cells[20 + it, 6].Value.ToString()) / Convert.ToDecimal(sheet.Cells[19 + it, 6].Value.ToString());
                }
                else
                {
                    sheet.Cells[21 + it, 2].Value = "";
                }

				SARange range;

				if (location.Equals("0"))
					range = sheet.Cells.get_Range(1, 1, 21, 6);
				else
					range = sheet.Cells.get_Range(1, 1, 21 + it, 6);
				sheet.PageSetup.PrintArea = range;

               
                sheet.Cells[22 + it, 2].Value = "";
				//sheet.Cells.MergeCells(21 + it, 2, 1, 5);
				//sheet.Cells[21 + it, 6].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
				//sheet.Cells[21+it,2].Value = "";
				
				it = 0;

			}//end of no data
		
		}//end of void



		protected void FormatData(SAWorksheet sheet)
		{
			// Format fields
			if(it!=0)
			{

                Area srcArea = sheet.worksheet.CreateArea(5, 0, 17, 6);
                CopyPasteProperties copyPastProps = xlApp.wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.AllPlusRowHeightAndColumnWidth);
                copyPastProps.CopyRowHeight = false;
                sheet.worksheet.CopyPaste(5 + it, 0, srcArea, copyPastProps);
                //for(int j = 0; j< 17; j++)	
                //{
                //    for(int r=1; r<7;r++)
                //    {
                //        sheet.Cells[5+it+j,r].Style = sheet.Cells[5+j,r].Style;
                //        sheet.Cells[5+it+j,r].Format = sheet.Cells[5+j,r].Format;
                //        sheet.Cells[6+it+j,1].Value = sheet.Cells[6+j,1].Value;	
                //    }
																								
                //}
                //sheet.Cells.MergeCells(6+it,1,1,6);
                //sheet.Cells[6+it,1].Value=sheet.Cells[6,1].Value;
                //sheet.Cells.MergeCells(7+it,1,1,3);
                //sheet.Cells[7+it,1].Value=sheet.Cells[7,1].Value;
//				sheet.Cells.MergeCells(16+it,1,1,6);
//
//				sheet.Cells[16+it,1].Value=sheet.Cells[16,1].Value;

                //sheet.Cells.MergeCells(21 + it, 2, 1, 5);                

                //sheet.Cells[7+it,4].Value = sheet.Cells[7,4].Value;
                //sheet.Cells[7+it,5].Value = sheet.Cells[7,5].Value;	
                //sheet.Cells[7+it,6].Value = sheet.Cells[7,6].Value;

                //sheet.Cells[8+it,2].Value=sheet.Cells[8,2].Value;
                //sheet.Cells[8+it,3].Value=sheet.Cells[8,3].Value;

                //sheet.Cells[9+it,2].Value=sheet.Cells[9,2].Value;
                //sheet.Cells[9+it,3].Value=sheet.Cells[9,3].Value;

                //sheet.Cells[10+it,2].Value=sheet.Cells[10,2].Value;
                //sheet.Cells[10+it,3].Value=sheet.Cells[10,3].Value;

                //sheet.Cells[11+it,2].Value=sheet.Cells[11,2].Value;
                //sheet.Cells[11+it,3].Value=sheet.Cells[11,3].Value;

                //sheet.Cells[12+it,2].Value=sheet.Cells[12,2].Value;
                //sheet.Cells[12+it,3].Value=sheet.Cells[12,3].Value;

                //sheet.Cells[13+it,2].Value=sheet.Cells[13,2].Value;
                //sheet.Cells[13+it,3].Value=sheet.Cells[13,3].Value;

                //sheet.Cells[14+it,2].Value=sheet.Cells[14,2].Value;
                //sheet.Cells[14+it,3].Value=sheet.Cells[14,3].Value;

                //sheet.Cells[15+it,2].Value=sheet.Cells[15,2].Value;
                //sheet.Cells[15+it,3].Value=sheet.Cells[15,3].Value;

                //sheet.Cells[17+it,2].Value=sheet.Cells[17,2].Value;
                //sheet.Cells[17+it,3].Value=sheet.Cells[17,3].Value;
                //sheet.Cells[17+it,4].Value=sheet.Cells[17,4].Value;
                //sheet.Cells[17+it,5].Value=sheet.Cells[17,5].Value;
 
                //sheet.Cells[18+it,2].Value=sheet.Cells[18,2].Value;
                //sheet.Cells[18+it,3].Value=sheet.Cells[18,3].Value;
                //sheet.Cells[18+it,4].Value = sheet.Cells[18,4].Value;
                //sheet.Cells[18+it,5].Value = sheet.Cells[18,5].Value;	
                //sheet.Cells[18+it,6].Value = sheet.Cells[18,6].Value;

                //sheet.Cells[19+it,2].Value=sheet.Cells[19,2].Value;
                //sheet.Cells[19+it,3].Value=sheet.Cells[19,3].Value;

                //sheet.Cells[20+it,2].Value=sheet.Cells[20,2].Value;
                //sheet.Cells[20+it,3].Value=sheet.Cells[20,3].Value;
	
			}

		}

		protected void MapData(string rw, double cellvalue,SAWorksheet sheet)
		{
			// Map Data
				switch(rw)
				{	
					case "7a":
						//Debug.WriteLine(rw);
						sheet.Cells[8+it,4].Value = cellvalue;
						break;
					case "8a":		
						sheet.Cells[9+it,4].Value = cellvalue;
						break;
					case "9a":		
						sheet.Cells[10+it,4].Value = cellvalue;
						break;
					case "10a":		
						sheet.Cells[11+it,4].Value = cellvalue;
						break;
					case "11a":		
						sheet.Cells[12+it,4].Value = cellvalue;
						break;
					case "12a":		
						sheet.Cells[13+it,4].Value = cellvalue;
						break;
					case "13a":		
						sheet.Cells[14+it,4].Value = cellvalue;
						break;
					case "14a":		
						sheet.Cells[15+it,4].Value = cellvalue;
						break;
					case "7b":		
						sheet.Cells[8+it,5].Value = cellvalue;
						break;
					case "8b":
						sheet.Cells[9+it,5].Value = cellvalue;
						break;
					case "9b":		
						sheet.Cells[10+it,5].Value = cellvalue;
						break;
					case "10b":		
						sheet.Cells[11+it,5].Value = cellvalue;
						break;
					case "11b":		
						sheet.Cells[12+it,5].Value = cellvalue;
						break;
					case "12b":		
						sheet.Cells[13+it,5].Value = cellvalue;
						break;
					case "13b":		
						sheet.Cells[14+it,5].Value = cellvalue;
						break;
					case "14b":		
						sheet.Cells[15+it,5].Value = cellvalue;
						break;
					case "7c":		
						sheet.Cells[8+it,6].Value = cellvalue;
						break;
					case "8c":	
						sheet.Cells[9+it,6].Value = cellvalue;
						break;
					case "9c":		
						sheet.Cells[10+it,6].Value = cellvalue;
						break;
					case "10c":		
						sheet.Cells[11+it,6].Value = cellvalue;
						break;
					case "11c":		
						sheet.Cells[12+it,6].Value = cellvalue;
						break;
					case "12c":		
						sheet.Cells[13+it,6].Value = cellvalue;
						break;
					case "13c":		
						sheet.Cells[14+it,6].Value = cellvalue;
						break;
					case "14c":		
						sheet.Cells[15+it,6].Value = cellvalue;
						break;
					case "24a":		
						sheet.Cells[17+it,6].Value = cellvalue;
						break;
					case "25a":		
						sheet.Cells[19+it,4].Value = cellvalue;
						break;
					case "26a":		
						sheet.Cells[20+it,4].Value = cellvalue;
						break;
					case "25b":		
						sheet.Cells[19+it,5].Value = cellvalue;
						break;
					case "26b":		
						sheet.Cells[20+it,5].Value = cellvalue;
						break;
					case "25c":		
						sheet.Cells[19+it,6].Value = cellvalue;
						break;
					case "26c":		
						sheet.Cells[20+it,6].Value = cellvalue;
						break;
				}

		}

		private SAWorksheet createOneSheet() 
		{
			if (sheetNumber == 0 ) 
			{
				sheetNumber=1;
			}
			else 
			{
				sheetNumber++; 
			}
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber];  
			sheet.ShowGridlines = 0;		
			return sheet; 
		}

		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			year = timeIn[0].Substring(0,4);
			string cy = year + "09";
			cyMonth = Convert.ToInt32(cy);
		}
		

		protected override void GetLocationList()
		{}

        protected string GetState(string location)
        {
            string retval = "";

            string sql = "Select Name From TState Where StateId = " + location;

            retval = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();

            return retval;
        }
	}
}