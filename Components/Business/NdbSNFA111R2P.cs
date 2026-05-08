/*
 * NdbSNFA111R2P
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNFA111R2P.cs 2     6/06/13 3:51p Jshi $
 * SNFA111-R2P SFMNP Annual Program Data Report (FNS-683A) (SNFA111-R2P)(begie nning FY 2008) - Submission Data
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
	#region Class NdbSNFA111R2P Summary
	/// <summary>	
	/// </summary>
	#endregion

	public class NdbSNFA111R2P : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		
		protected int sheetNumber;
		
		protected int cyMonth;
		bool ndata = false;		//if no data for selected criteria
	
		int it = 0;		//step count
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN"};
		
		public NdbSNFA111R2P() 
		{
			this.ReportName = "SNFA111R2P";
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{			

			FYHeader = "FISCAL YEAR " + year ;
				
			xlApp = new SAExcelApplication();
			
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA111R2P.xlsx", false);						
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
			
			else 
			{		
				    xlApp.Worksheets[1].Copy();
					ShowData(location,cyMonth);
					ShowData("0",cyMonth);	//US total								
			}
//			for(int i=sheetNumber+1;i<10;i++)
//			{
//				xlApp.Worksheets[i].Visible= SoftArtisans.ExcelWriter.SAXlSheetVisibility.saxlSheetHidden;
//			}
//	        xlApp.Worksheets[1].Visible= SoftArtisans.ExcelWriter.SAXlSheetVisibility.saxlSheetHidden;
			return xlApp;
		}

				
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
			else	//State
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
				SAWorksheet sheet;
				sheet = createOneSheet();
				//				SoftArtisans.ExcelWriter.SARange cellRange = sheet.Cells.get_Range(7,1,24,6);
			
				// Report Header
				sheet.Cells[3,2].Value = FYHeader; // Fiscal Year
				sheet.Cells[1,6].Value = reportDate; // Date
				sheet.Cells[2,6].Value = reportTime; // Date Time
				
				DataSet dsre;
				
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[2,1].Value = "NATIONAL"; 
					sheet.Name = "US";
				}
				else
				{
					DataSet dspage,ds;
					//					int p = 2;	//count regional pages number on bottom tag
					
					dspage = GetPage(location,cyMonth);		//layout data 
					DataTable table1 = dspage.Tables[0];	
					int count = table1.Rows.Count;
					
					ds = GetData(location, cymonth);	//state data
				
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
							
						}						
						it =it + 11;		//next state
																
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
								
				//print on the contents area
				SARange range;

				if (location.Equals("0"))
					range = sheet.Cells.get_Range(1, 1, 13, 6);
				else
					range = sheet.Cells.get_Range(1, 1, 13 + it, 6);

				sheet.PageSetup.PrintArea = range;				
				it = 0;
			}//end of no data
		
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
		
		protected void FormatData(SAWorksheet sheet)
		{
			if((it!=0))
			{
				for(int j = 0; j< 8; j++)	
				{
					for(int r=1; r<7;r++)
					{
						
						sheet.Cells[5+it+j,r].Style = sheet.Cells[5+j,r].Style;
						sheet.Cells[5+it+j,r].Format = sheet.Cells[5+j,r].Format;
						sheet.Cells[6+it+j,1].Value = sheet.Cells[6+j,1].Value; 
					}
				}

				sheet.Cells.MergeCells(6 +it,1,1,6);
				// sheet.Cells[6+it,1].Format=sheet.Cells[6,1].Format;
				//sheet.Cells[6+it,1].Style=sheet.Cells[6,1].Style;
				sheet.Cells[6+it,1].Value=sheet.Cells[6,1].Value;
				   				
					
				sheet.Cells.MergeCells(7 +it,1,1,2);
				// sheet.Cells[7+it,1].Format=sheet.Cells[7,1].Format;
				//sheet.Cells[7+it,1].Style=sheet.Cells[7,1].Style;
				sheet.Cells[7+it,1].Value = sheet.Cells[7,1].Value;
 
				sheet.Cells.MergeCells(7+it,3,1,4);
				//sheet.Cells[7+it,3].Format=sheet.Cells[7,3].Format;
				//sheet.Cells[7+it,3].Style=sheet.Cells[7,3].Style;
				sheet.Cells[7+it,3].Value = sheet.Cells[7,3].Value;
								
				sheet.Cells[8+it,3].Value = sheet.Cells[8,3].Value;	
				sheet.Cells[9+it,3].Value = sheet.Cells[9,3].Value;	
				sheet.Cells[10+it,3].Value = sheet.Cells[10,3].Value;	
				sheet.Cells[11+it,3].Value = sheet.Cells[11,3].Value;	
				sheet.Cells[12+it,3].Value = sheet.Cells[12,3].Value;	
			}
		}
		protected void MapData(string rw, double cellvalue,SAWorksheet sheet)
		{
			switch(rw)
			{
				case "15a":
                     sheet.Cells[8+it,2].Value = cellvalue;
					 break;
				case "16a":
                     sheet.Cells[9+it,2].Value = cellvalue;
					 break;
				case "17a":
                     sheet.Cells[10+it,2].Value = cellvalue;
					 break;
				case "18a":
                     sheet.Cells[11+it,2].Value = cellvalue;
					 break;
				case "19a":
                     sheet.Cells[8+it,6].Value = cellvalue;
					 break;
				case "20a":
                     sheet.Cells[9+it,6].Value = cellvalue;
					 break;
				case "21a":
                     sheet.Cells[10+it,6].Value = cellvalue;
					 break;
				case "22a":
                     sheet.Cells[11+it,6].Value = cellvalue;
					 break;
				case "23a":
                      sheet.Cells[12+it,6].Value = cellvalue;
					break;
				}			
				
		}
		protected override void GetLocationList() 
		{
			
		}

        protected string GetState(string location)
        {
            string retval = "";

            string sql = "Select Name From TState Where StateId = " + location;

            retval = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();

            return retval;
        }
	}
}
