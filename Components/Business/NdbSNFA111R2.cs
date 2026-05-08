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
	#region Class NdbSNFA111R2 Summary
	/// <summary>
	/// Summary description CER 1571
	/// Requirement  : Separate Report for select before and after FY 2008
	///				   if selected FY before 2008 call NdbSNFA111R1 which handle Form SF-269A(short)
	///				   else call NdbSNFA111R2 which handle Form FNS-683A
	/// Created By   : Xiuping
	/// Created Date : 02/26/2009
	/// Description  : Using the same logic to handle 2 report for the 2 forms SF-269A(short)
	///				   and FNS-683A for FY before or after FY 2008.	
	///				   All logics are implemented on class NdbSNFA111R1
    /// </summary>
	#endregion	

    public class NdbSNFA111R2 : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		
		protected int sheetNumber = 1;
		
		protected int cyMonth;
		bool ndata = false;		//if no data for selected criteria
	
		int it = 0;		//step count //not used after CR 2312
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN"};
		
		public NdbSNFA111R2() 
		{
			this.ReportName = "SNFA111R2";
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{
			//int timeStrYear;
			//string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			//timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));

			FYHeader = "FISCAL YEAR " + year ;
				
			xlApp = new SAExcelApplication();
			
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA111R2.xlsx", false);
	
			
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

				for (int l = -8; l < -1; l++)
				{	
					ShowData(l.ToString(),cyMonth);
					
				}

				ShowData("0",cyMonth);//US total

			}
			
			else
			{
				/**********
				 Region/ State
				***********/
                ShowData(location,cyMonth);
				ShowData("0",cyMonth);	//US total
			}

            xlApp.Worksheets[1].Visible = SAXlSheetVisibility.saxlSheetVeryHidden;
            xlApp.Worksheets[2].Select();

			return xlApp;
		}

		
		//the data for page format
		private DataSet GetPage(string location, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 

			SELECT Distinct A.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID 
			FROM TAgency A
            inner join TState S
            on A.StateID = S.StateID $LOCATION$
            inner join 
            (Select Agencyid FROM TAgency_Program_FormWhen where Formid ='683A' and
				Programid ='SFMNP' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW   
            on APFW.Agencyid=A.Agencyid "
            );	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$","AND S.STATEID = " + location.ToString()); 
			else
				sql.Replace("$LOCATION$","AND S.REGIONID = " + location.ToString()); 
				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 

		//get STATE data     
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
			Where S.agencyId= A.agencyID and s.onCYmonth = $CM$
			and statusid ='P'
			)
			and statusid ='P'
			ORDER BY S.AGENCYID,ROW
			");	
			// 
			if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", "  R.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", "  ST.StateId = " + location.ToString());
				
			sql.Replace("$CM$", cyMonth.ToString());
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}    
   
		//get regional or US total 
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

        //location can be US - 0, RegionId, StateId
        private void ShowData(string location, int cymonth)
        {
            string remarkContents = "";
            DataSet dspage, ds;
            SAWorksheet sheet;
            string statecode = "";

            if (!location.Equals("0"))	//location is region or state:
            {

                dspage = GetPage(location, cyMonth);		//layout data 
                DataTable table1 = dspage.Tables[0];
                int count = table1.Rows.Count;

                //if there is no data for that state or region:
                if (count == 0)
                {
                    sheet = createOneSheet();
                    // Report Header
                    sheet.Cells[3, 2].Value = FYHeader;
                    sheet.Cells[1, 6].Value = reportDate;
                    sheet.Cells[2, 6].Value = reportTime;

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
                    return;
                }

                ds = GetData(location, cymonth);    //data of latest submissions for all agencies in that location
                DataTable table2 = ds.Tables[0];	//state or region data table
                
                for (int i = 0; i < count; i++)		//loop page data -- each page corresponds to one agency
                {
                    sheet = createOneSheet();

                    // Report Header
                    sheet.Cells[3, 2].Value = FYHeader;
                    sheet.Cells[1, 6].Value = reportDate;
                    sheet.Cells[2, 6].Value = reportTime;

                    //print Agency Information
                    table2.DefaultView.RowFilter = "AgencyId = '" + (string)table1.Rows[i].ItemArray.GetValue(0) + "'";
                    sheet.Cells[2, 1].Value = "STATE:" + (string)table1.Rows[i].ItemArray.GetValue(1); 
                    sheet.Cells[5, 1].Value = (string)table1.Rows[i].ItemArray.GetValue(0);		//agency ID			
                    sheet.Cells[5, 2].Value = (string)table1.Rows[i].ItemArray.GetValue(2);		//name
                    
                    if (statecode != (string)table1.Rows[i].ItemArray.GetValue(3))
                    {   //first appear, use state code as the sheet name
                        statecode = (string)table1.Rows[i].ItemArray.GetValue(3);
                        sheet.Name = statecode;
                    }
                    else
                    {   //repeated appear, use statecode + agencyId as the sheet name
                        sheet.Name = statecode + (string)table1.Rows[i].ItemArray.GetValue(0);		//agency ID		
                    }

                    DataView dv = table2.DefaultView;

                    // Get state data + Remark
                    foreach (DataRowView row in dv)	//loop starts here
                    {
                        string rw = row[0].ToString();

                        double cellvalue = Convert.ToDouble(row[1]);

                        MapData(rw, cellvalue, sheet);
                        remarkContents = row[6].ToString().Replace("\r", "").Replace("\n", "").Trim();

                        //dynamic expand lines when remark is longer 1 line can hold

                        int remarkLength = 0, lines = 0;
                        double standardHeight;

                        standardHeight = sheet.Cells.StandardHeight;

                        remarkLength = remarkContents.Length;
                        lines = remarkLength / 114 + 1;

                        sheet.Cells.set_RowHeight(30, lines * standardHeight);
                        sheet.Cells[30, 2].Value = remarkContents;

                        //-----------------------------------------
                    }
                    if ((sheet.Cells[27, 6].Value.ToString().Trim().Length > 0) && (Convert.ToDecimal(sheet.Cells[27, 6].Value.ToString()) > 0) && (sheet.Cells[28, 6].Value.ToString().Trim().Length > 0))
                    {
                        sheet.Cells[29, 2].Value = Convert.ToDecimal(sheet.Cells[28, 6].Value.ToString()) / Convert.ToDecimal(sheet.Cells[27, 6].Value.ToString());
                    }
                    else
                    {
                        sheet.Cells[29, 2].Value = "";
                    }

                    if (Convert.ToInt32(location) > 0)
                        location = (string)table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid

                }//End looping pages 
            }

            //***********************************//
            //Put the sheet for region or US
            //***********************************//
            
            sheet = createOneSheet(); //Get a new sheet for region or US
            
            DataSet dsre = GetReData(location, cyMonth);	//region or US total data

            DataTable table3 = dsre.Tables[0];

            DataView dv3 = table3.DefaultView;

            // Report Header
            sheet.Cells[3, 2].Value = FYHeader;
            sheet.Cells[1, 6].Value = reportDate;
            sheet.Cells[2, 6].Value = reportTime;

            if (location.Equals("0"))	//US total
            {
                sheet.Cells[2, 1].Value = "NATIONAL";
                sheet.Name = "US";
            }
            else if (int.Parse(location) < 0)
            {
                sheet.Cells[2, 1].Value = "REGION:" + regionName[8 + int.Parse(location)];
                sheet.Name = regionName[8 + int.Parse(location)];
            }

            foreach (DataRowView row in dv3)	//loop starts here
            {
                string rw = row[0].ToString();
                double cellvalue = Convert.ToDouble(row[1]);

                MapData(rw, cellvalue, sheet);

            }
            if (location.Equals("0"))	//US total
            {
                sheet.Cells[5, 1].Value = "NATIONAL TOTAL";
                sheet.Cells[5, 2].Value = null;
            }
            else
            {
                sheet.Cells[5, 1].Value = "REGIONAL TOTAL";
                sheet.Cells[5, 2].Value = null;
            }

            if ((sheet.Cells[27, 6].Value.ToString().Trim().Length > 0) && (Convert.ToDecimal(sheet.Cells[27, 6].Value.ToString()) > 0) && (sheet.Cells[28, 6].Value.ToString().Trim().Length > 0))
            {
                sheet.Cells[29, 2].Value = Convert.ToDecimal(sheet.Cells[28, 6].Value.ToString()) / Convert.ToDecimal(sheet.Cells[27, 6].Value.ToString());
            }
            else
            {
                sheet.Cells[29, 2].Value = "";
            }

            
        }
		
		
		protected void MapData(string rw, double cellvalue,SAWorksheet sheet)
		{
			
			// Format fields
			// Format data block
			

			// Map Data

			switch(rw)
			{	
				case "7a":
					Debug.WriteLine(rw);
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
				case "15a":
					sheet.Cells[19+it,2].Value = cellvalue;
					break;
				case "16a":		
					sheet.Cells[20+it,2].Value = cellvalue;
					break;
				case "17a":		
					sheet.Cells[21+it,2].Value = cellvalue;
					break;
				case "18a":		
					sheet.Cells[22+it,2].Value = cellvalue;
					break;
				case "19a":
					sheet.Cells[19+it,6].Value = cellvalue;
					break;
				case "20a":		
					sheet.Cells[20+it,6].Value = cellvalue;
					break;
				case "21a":		
					sheet.Cells[21+it,6].Value = cellvalue;
					break;
				case "22a":		
					sheet.Cells[22+it,6].Value = cellvalue;
					break;
				case "23a":		
					sheet.Cells[23+it,6].Value = cellvalue;
					break;	
				case "24a":		
					sheet.Cells[25+it,6].Value = cellvalue;
					break;	
				case "25a":		
					sheet.Cells[27+it,4].Value = cellvalue;
					break;
				case "26a":		
					sheet.Cells[28+it,4].Value = cellvalue;
					break;
				case "25b":		
					sheet.Cells[27+it,5].Value = cellvalue;
					break;
				case "26b":		
					sheet.Cells[28+it,5].Value = cellvalue;
					break;
				case "25c":		
					sheet.Cells[27+it,6].Value = cellvalue;
					break;
				case "26c":		
					sheet.Cells[28+it,6].Value = cellvalue;
					break;
			}

		}


        private SAWorksheet createOneSheet()
        {
            xlApp.Worksheets[1].Copy();
            sheetNumber++;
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
		{
			//			//this.LocationList = "0";
			//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//			this.LocationList = locationIn[0].ToString();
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