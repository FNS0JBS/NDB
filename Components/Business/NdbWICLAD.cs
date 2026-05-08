using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;
using System.Collections.Generic;

namespace Ndb8.Business 
{
	public class NdbWICLAD : NdbReport 
	{
		protected string[] timeArray;
		protected string ProgramId;					
				
		int WorksheetMaxCount=70,worksheetCount=0;
		string[] WorksheetNames;		
		string sql,sqlITO,State3;		
		DataSet dataSR,dataSRITO,dataSRCount,dataSRName,dataSRCount1;
		DataSet dataSRCount2,dataSRCount3,dataSRCount4,dataSRCount5,dataSRCount6,dataSRCount7;
		int StateTot=0,RegionTot=0, ITOTot=0;
		int StateTotClinics=0,RegionTotClinics=0,ITOTotClinics=0;		
		protected string reportName,reportTemplatePath,WorksheetName;
		protected int tabIndex = 1,a1=0,a2=0,a1ITO=0,a2ITO=0;
		protected string[] monthName = new string[] {"January","February","March", "April", "May", "June","July", "August", "September", "October","November","December"};

        protected enum SheetType { Region = 1, State = 2, RegionTotal=3, USTotal=4 };
        protected Dictionary<string, int> dicSheetName = new Dictionary<string, int>(); //mapping between sheetname and location Id


        //int[] A = new int[8];int[] B = new int[8];int[] C = new int[8];
        public string Note = "Users should anticipate changes in future reports until states submit final report.";
				
		public NdbWICLAD() 
		{
			this.ReportName = "WICLAD";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			WorksheetNames = new string [WorksheetMaxCount];
			string sql;			
			sql = "SELECT RegionId, Name, Shortname from TRegion where regionid <> -1";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];
			
			reportName = this.ReportName;
			this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.reportName+".xlsx";

            SAExcelApplication xlApp = new SAExcelApplication();
			xlApp.Open(reportTemplatePath,false);

            process(xlApp);

            //hide the first 3 templates
            xlApp.Worksheets[1].Visible = 0;
            xlApp.Worksheets[2].Visible = 0;
            xlApp.Worksheets[3].Visible = 0;
            //move the US total to the last sheet
            xlApp.Worksheets.workSheets.MoveSheet(xlApp.Worksheets[4].worksheet, xlApp.Worksheets.Count);
            xlApp.Worksheets[4].Select();

            return xlApp;						
		}

        
        protected virtual SAWorksheet CreateSheet(SAExcelApplication xlApp, string sheetName, int locationId, SheetType type, string regionName="", string stateName="")
        {
            Workbook workbook = xlApp.wb;
            //sheet 1: Region, sheet 2: State, sheet 3: Region total, sheet 4: US total, however worksheet is 0-based, (SAWorksheets is 1-based)
            workbook.Worksheets.CopySheet(workbook.Worksheets[(int)type -1], workbook.Worksheets.Count, sheetName);
            dicSheetName.Add(sheetName, locationId);

            //Worksheet sheet = workbook.Worksheets[workbook.Worksheets.Count];
            SAWorksheet sheet = xlApp.Worksheets[sheetName];

            //hard-coded parts:
            if (type==SheetType.RegionTotal || type==SheetType.State || type==SheetType.USTotal)
            sheet.Cells[3, 6].Value = "WOMEN,INFANTS AND CHILDREN (WIC) LOCAL AGENCY/CLINIC DIRECTORY FOR " + monthName[System.DateTime.Today.Month - 1] + " " + System.DateTime.Today.Day.ToString() + ", " + System.DateTime.Today.Year.ToString();

            if (type == SheetType.Region) //region name
                sheet.Cells[9, 5].Value = regionName.ToUpper();   //ex: WESTERN REGION

            if (type == SheetType.State)
                sheet.Cells[1, 10].Value = regionName + " - " + stateName.ToUpper();

            if (type == SheetType.RegionTotal)
                sheet.Cells[1, 7].Value = regionName + " - REGIONAL TOTALS";


            return sheet;

        }

        protected virtual DataTable GetStates(int regionId)
        {
            string sql = @"select R.Shortname as regionName, R.Name as regionLongName, ST.shortname as stateName, ST.name as stateLongName, ST.stateId from D2I..TState ST 
inner join TRegion R on ST.regionId = R.RegionId
where R.RegionId = " + regionId + " Order by ST.StateId";
            DataTable dt = new DataTable();
            using (SqlConnection conn = new SqlConnection(NdbConfiguration.ConnectionString))
            {
                conn.Open();
                SqlDataAdapter adp = new SqlDataAdapter(sql, conn);
                adp.Fill(dt);
            }
            return dt;
        }

        //because of region realignment, we change the hard-coded template to be dynamically generated.
        public virtual void process(SAExcelApplication xlApp)
        {
            SAWorksheet sheet;
            //looping through all regions (except DOD) and states within the region
            for(int regionId = -8; regionId < -1; regionId++)
            {

                DataTable dt = GetStates(regionId);
                    
                for(int i = 0; i < dt.Rows.Count; i++)
                {
                    DataRow dr = dt.Rows[i];
                    // region cover
                    if (i == 0)
                    {
                        sheet = CreateSheet(xlApp, dr["regionName"].ToString(), regionId, SheetType.Region, dr["regionLongName"].ToString());
                        processlisting(sheet, xlApp, regionId);
                    }
                    // state
                    sheet = CreateSheet(xlApp, dr["stateName"].ToString(), Convert.ToInt32(dr["stateId"]), SheetType.State, dr["regionName"].ToString(), dr["stateLongName"].ToString());
                    processState(sheet, xlApp, Convert.ToInt32(dr["stateId"]));
                    // region total (the last state)
                    if (i == dt.Rows.Count - 1)
                    {
                        sheet = CreateSheet(xlApp, dr["regionName"].ToString() + " TOTAL", regionId, SheetType.RegionTotal, dr["regionName"].ToString());
                        processtotals(sheet, xlApp, regionId);
                    }
                }
                

                
            }



        }

		public virtual void processState(SAWorksheet sheet, SAExcelApplication xlApp, int stateId)
        {
            string stateIdStr = String.Format("{0:00}", stateId);   //9 -> 09
            string sql = GetSql(stateIdStr);   
            string sqlITO = stateId == 4 ? GetSqlITOArizona(stateIdStr) : GetSqlITO(stateIdStr);

            SAPageSetup pagesetup = sheet.PageSetup; // xlApp.Worksheets[worksheetCount].PageSetup;
            pagesetup.SetPrintTitleRows(1, 5);//For repeating header for each sheet.
                                              //These are the 2 datasets for showing for all regular states for Admin,Admin deleted,Indian and Indian deleted records.
            dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            dataSRITO = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlITO);

            int a = dataSR.Tables[0].Rows.Count;//Total count of Non ITo agencies:
            int aITO = dataSRITO.Tables[0].Rows.Count;
            //if (a > 0)
            //{
            for (int i = 0; i < a; i++)
            {
                if (dataSR.Tables[0].Rows[i]["Status"].ToString() == "Y")
                {
                    a1 = a1 + 1;
                }
                else if (dataSR.Tables[0].Rows[i]["Status"].ToString() == "N")
                {
                    a2 = a2 + 1;
                }
            }
            //}
            //ITO
            if (aITO > 0)
            {
                for (int i = 0; i < aITO; i++)
                {
                    if (dataSRITO.Tables[0].Rows[i]["Status"].ToString() == "Y")
                    {
                        a1ITO = a1ITO + 1;
                    }
                    else if (dataSRITO.Tables[0].Rows[i]["Status"].ToString() == "N")
                    {
                        a2ITO = a2ITO + 1;
                    }
                }
            }
            //Administering Agency
            if (a > 0)
            {
                for (int j = 0; j < a1; j++)
                {//This below if statement is to not show the AgencyId if there is a ClinicId
                    if (dataSR.Tables[0].Rows[j]["ClinicId"] != DBNull.Value)
                    {
                        //sheet.Cells[6+j,1].Value="";
                        //sheet.Cells[6+j,2].Value="";
                        //sheet.Cells[6+j,3].Value="";
                        //sheet.Cells[6+j,4].Value="";

                        sheet.Cells[6 + j, 5].Value = dataSR.Tables[0].Rows[j]["Name"];
                        sheet.Cells[6 + j, 6].Value = dataSR.Tables[0].Rows[j]["Address1"];
                        sheet.Cells[6 + j, 7].Value = dataSR.Tables[0].Rows[j]["Address2"];
                    }

                    else
                    {


                        sheet.Cells[6 + j, 6].Value = dataSR.Tables[0].Rows[j]["Name"];
                        sheet.Cells[6 + j, 7].Value = dataSR.Tables[0].Rows[j]["Address1"];
                        sheet.Cells[6 + j, 8].Value = dataSR.Tables[0].Rows[j]["Address2"];

                    }
                    sheet.Cells[6 + j, 1].Value = dataSR.Tables[0].Rows[j]["L1"];
                    sheet.Cells[6 + j, 2].Value = dataSR.Tables[0].Rows[j]["L2"];
                    sheet.Cells[6 + j, 3].Value = dataSR.Tables[0].Rows[j]["L3"];
                    sheet.Cells[6 + j, 4].Value = dataSR.Tables[0].Rows[j]["L4"];
                    sheet.Cells[6 + j, 9].Value = dataSR.Tables[0].Rows[j]["City"];
                    sheet.Cells[6 + j, 10].Value = dataSR.Tables[0].Rows[j]["State"];
                    sheet.Cells[6 + j, 11].Value = dataSR.Tables[0].Rows[j]["Z1"];
                    sheet.Cells[6 + j, 12].Value = dataSR.Tables[0].Rows[j]["Z2"];
                    sheet.Cells[6 + j, 13].Value = dataSR.Tables[0].Rows[j]["P1"];
                    sheet.Cells[6 + j, 14].Value = dataSR.Tables[0].Rows[j]["P2"];
                    sheet.Cells[6 + j, 15].Value = dataSR.Tables[0].Rows[j]["P3"];
                }
                //Administering Agency Deleted
                for (int k = 0; k < a2; k++)
                {
                    sheet.Cells[a1 + 7, 5].Format.Font.Bold = 1;
                    sheet.Cells[a1 + 7, 5].Value = "Administering Agency Deleted";
                    //Here its 10 from 5 initial rows before start of data and then after showing Administering Agency, we leave 5 rows for Admin Agencies Deleted:
                    //This below if statement is to not show the AgencyId if there is a ClinicId
                    if (dataSR.Tables[0].Rows[a1 + k]["ClinicId"] != DBNull.Value)
                    {
                        //sheet.Cells[a1+8+k,1].Value="";
                        //sheet.Cells[a1+8+k,2].Value="";
                        //sheet.Cells[a1+8+k,3].Value="";
                        //sheet.Cells[a1+8+k,4].Value="";

                        sheet.Cells[a1 + 8 + k, 5].Value = dataSR.Tables[0].Rows[a1 + k]["Name"];
                        sheet.Cells[a1 + 8 + k, 6].Value = dataSR.Tables[0].Rows[a1 + k]["Address1"];
                        sheet.Cells[a1 + 8 + k, 7].Value = dataSR.Tables[0].Rows[a1 + k]["Address2"];

                    }
                    else
                    {

                        sheet.Cells[a1 + 8 + k, 6].Value = dataSR.Tables[0].Rows[a1 + k]["Name"];
                        sheet.Cells[a1 + 8 + k, 7].Value = dataSR.Tables[0].Rows[a1 + k]["Address1"];
                        sheet.Cells[a1 + 8 + k, 8].Value = dataSR.Tables[0].Rows[a1 + k]["Address2"];

                    }
                    sheet.Cells[a1 + 8 + k, 1].Value = dataSR.Tables[0].Rows[a1 + k]["L1"];
                    sheet.Cells[a1 + 8 + k, 2].Value = dataSR.Tables[0].Rows[a1 + k]["L2"];
                    sheet.Cells[a1 + 8 + k, 3].Value = dataSR.Tables[0].Rows[a1 + k]["L3"];
                    sheet.Cells[a1 + 8 + k, 4].Value = dataSR.Tables[0].Rows[a1 + k]["L4"];

                    sheet.Cells[a1 + 8 + k, 9].Value = dataSR.Tables[0].Rows[a1 + k]["City"];
                    sheet.Cells[a1 + 8 + k, 10].Value = dataSR.Tables[0].Rows[a1 + k]["State"];
                    sheet.Cells[a1 + 8 + k, 11].Value = dataSR.Tables[0].Rows[a1 + k]["Z1"];
                    sheet.Cells[a1 + 8 + k, 12].Value = dataSR.Tables[0].Rows[a1 + k]["Z2"];
                    sheet.Cells[a1 + 8 + k, 13].Value = dataSR.Tables[0].Rows[a1 + k]["P1"];
                    sheet.Cells[a1 + 8 + k, 14].Value = dataSR.Tables[0].Rows[a1 + k]["P2"];
                    sheet.Cells[a1 + 8 + k, 15].Value = dataSR.Tables[0].Rows[a1 + k]["P3"];
                }
                //INDIAN AGENCY
                if (aITO > 0)
                {
                    for (int j = 0; j < a1ITO; j++)
                    {
                        sheet.Cells[a1 + a2 + 9, 5].Format.Font.Bold = 1;
                        sheet.Cells[a1 + a2 + 9, 5].Value = "INDIAN AGENCY";

                        string one = dataSRITO.Tables[0].Rows[j]["LocalAgencyId"].ToString();
                        //This below if statement is to not show the AgencyId if there is a ClinicId
                        if (dataSRITO.Tables[0].Rows[j]["ClinicId"] != DBNull.Value || (one.Length == 7))
                        {
                            //sheet.Cells[a1+a2+10+j,1].Value="";
                            //sheet.Cells[a1+a2+10+j,2].Value="";
                            //sheet.Cells[a1+a2+10+j,3].Value="";
                            //sheet.Cells[a1+a2+10+j,4].Value="";
                            sheet.Cells[a1 + a2 + 10 + j, 1].Value = dataSRITO.Tables[0].Rows[j]["L1"];
                            sheet.Cells[a1 + a2 + 10 + j, 2].Value = dataSRITO.Tables[0].Rows[j]["L2"];
                            sheet.Cells[a1 + a2 + 10 + j, 3].Value = dataSRITO.Tables[0].Rows[j]["L3"];
                            sheet.Cells[a1 + a2 + 10 + j, 4].Value = dataSRITO.Tables[0].Rows[j]["L4"];

                        }
                        else
                        {
                            sheet.Cells[a1 + a2 + 10 + j, 1].Value = dataSRITO.Tables[0].Rows[j]["L1"];
                            sheet.Cells[a1 + a2 + 10 + j, 2].Value = dataSRITO.Tables[0].Rows[j]["L2"];
                            sheet.Cells[a1 + a2 + 10 + j, 3].Value = dataSRITO.Tables[0].Rows[j]["L3"];
                            sheet.Cells[a1 + a2 + 10 + j, 4].Value = dataSRITO.Tables[0].Rows[j]["L4"];
                        }

                        if (one.Length == 7)
                        {
                            sheet.Cells[a1 + a2 + 10 + j, 6].Value = dataSRITO.Tables[0].Rows[j]["Name"];
                            sheet.Cells[a1 + a2 + 10 + j, 15].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 7].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 8].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 9].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 10].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 11].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 12].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 13].Value = "";
                            sheet.Cells[a1 + a2 + 10 + j, 14].Value = "";
                        }
                        else
                        {
                            sheet.Cells[a1 + a2 + 10 + j, 6].Value = dataSRITO.Tables[0].Rows[j]["Name"];
                            sheet.Cells[a1 + a2 + 10 + j, 7].Value = dataSRITO.Tables[0].Rows[j]["Address1"];
                            sheet.Cells[a1 + a2 + 10 + j, 8].Value = dataSRITO.Tables[0].Rows[j]["Address2"];
                            sheet.Cells[a1 + a2 + 10 + j, 9].Value = dataSRITO.Tables[0].Rows[j]["City"];
                            sheet.Cells[a1 + a2 + 10 + j, 10].Value = dataSRITO.Tables[0].Rows[j]["State"];
                            sheet.Cells[a1 + a2 + 10 + j, 11].Value = dataSRITO.Tables[0].Rows[j]["Z1"];
                            sheet.Cells[a1 + a2 + 10 + j, 12].Value = dataSRITO.Tables[0].Rows[j]["Z2"];
                            sheet.Cells[a1 + a2 + 10 + j, 13].Value = dataSRITO.Tables[0].Rows[j]["P1"];
                            sheet.Cells[a1 + a2 + 10 + j, 14].Value = dataSRITO.Tables[0].Rows[j]["P2"];
                            sheet.Cells[a1 + a2 + 10 + j, 15].Value = dataSRITO.Tables[0].Rows[j]["P3"];
                        }

                    }   //End of Indian Agency		
                        //Indian Agency Deleted
                    for (int k = 0; k < a2ITO; k++)
                    {
                        sheet.Cells[a1 + a2 + a1ITO + 11, 5].Format.Font.Bold = 1;
                        sheet.Cells[a1 + a2 + a1ITO + 11, 5].Value = "Indian Agency Deleted";
                        //Here its 10 from 5 initial rows before start of data and then after showing Adinistering Agency, we leave 5 rows for Admin Agencies Deleted:
                        //This below if statement is to not show the AgencyId if there is a ClinicId
                        if ((dataSRITO.Tables[0].Rows[a1ITO + k]["ClinicId"] != DBNull.Value) && (dataSRITO.Tables[0].Rows[a1ITO + k]["Status"].ToString() == "Y"))
                        {
                            //sheet.Cells[a1+a2+a1ITO+12+k,1].Value="";
                            //sheet.Cells[a1+a2+a1ITO+12+k,2].Value="";
                            //sheet.Cells[a1+a2+a1ITO+12+k,3].Value="";
                            //sheet.Cells[a1+a2+a1ITO+12+k,4].Value="";

                            sheet.Cells[a1 + a2 + a1ITO + 12 + k, 5].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Name"];
                            sheet.Cells[a1 + a2 + a1ITO + 12 + k, 6].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Address1"];
                            sheet.Cells[a1 + a2 + a1ITO + 12 + k, 7].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Address2"];

                        }
                        else
                        {


                            sheet.Cells[a1 + a2 + a1ITO + 12 + k, 6].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Name"];
                            sheet.Cells[a1 + a2 + a1ITO + 12 + k, 7].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Address1"];
                            sheet.Cells[a1 + a2 + a1ITO + 12 + k, 8].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Address2"];

                        }
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 1].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["L1"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 2].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["L2"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 3].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["L3"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 4].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["L4"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 9].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["City"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 10].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["State"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 11].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Z1"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 12].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["Z2"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 13].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["P1"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 14].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["P2"];
                        sheet.Cells[a1 + a2 + a1ITO + 12 + k, 15].Value = dataSRITO.Tables[0].Rows[a1ITO + k]["P3"];
                    }
                    a1ITO = 0; a2ITO = 0;   //Reset	
                }
                a1 = 0; a2 = 0;//Reset the Administering count
            }//close of main "forloop"
        }

		//For getting Totals sheet like 'NERO Total'
		public virtual void processtotals(SAWorksheet sheet,SAExcelApplication xlApp,int regionId)
		{   //Title
            sheet.Cells[3, 2].Value = "WOMEN,INFANTS AND CHILDREN (WIC) LOCAL AGENCY/CLINIC DIRECTORY FOR " + monthName[System.DateTime.Today.Month - 1] + " " + System.DateTime.Today.Day.ToString() + ", " + System.DateTime.Today.Year.ToString();
			string sqlcount2;
			//Below is to pass all the states in one region to the query and check whether they have any clinics, if not do not show the title Clinics
			//switch (regionId.ToString())
			//		{
			//			case "-8":  worksheetCount=9;State3 = "'09','23','25','33','36','44','50'";break;
			//			case "-7":  worksheetCount=20;State3 = "'10','11','24','34','42','43','51','52','54'";break;
			//			case "-6":  worksheetCount=30;State3 = "'01','12','13','21','28','37','45','47'";break;
			//			case "-5":  worksheetCount=38;State3 = "'17','18','26','27','39','55'";break;
			//			case "-4":  worksheetCount=45;State3 = "'05','22','35','40','48'";break;
			//			case "-3":  worksheetCount=57;State3 = "'08','19','20','29','30','31','38','46','49','56'";break;
			//			case "-2":  worksheetCount=70;State3 = "'02','03','04','06','14','15','16','32','41','53','75'";break;
			//		    //case "0":  worksheetCount=71;break;
			//		}
            //replace the hard-coding
            DataTable dt = GetStates(regionId);
            State3 = "";
            for (int j = 0; j < dt.Rows.Count; j++) { State3 += dt.Rows[j]["StateId"].ToString() + ","; }
            State3 = State3.TrimEnd(',');

					string sqlcount = GetSqlCount(State3,false);
					dataSRCount = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount);
					           
					if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
					{
						sheet.Cells[7,3].Value = "STATE AGENCIES";
						sheet.Cells[7,4].Value = "CLINICS ";
						sheet.Cells[7,5].Value = "LOCAL AGENCIES";
						sheet.Cells[7,3].Format.Font.Bold = 1;
						sheet.Cells[7,4].Format.Font.Bold = 1;
						sheet.Cells[7,5].Format.Font.Bold = 1;
						//Borders
						for (int m=3;m<6;m++)
						{
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                            
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
							sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
							sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
							sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
							sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
						
						}
					}
					else 					
					{
						sheet.Cells[7,3].Value = "STATE AGENCIES";
						sheet.Cells[7,4].Value = "LOCAL AGENCIES";
						sheet.Cells[7,3].Format.Font.Bold = 1;
						sheet.Cells[7,4].Format.Font.Bold = 1;
						for (int m=3;m<5;m++)
						{
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
							sheet.Cells[7,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                    
                            sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
							sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
							sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
							sheet.Cells[8,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
						}
					}    
					
					string StateName = "select StateId,Name from tstate where regionid = '"+regionId+"'";
					dataSRName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, StateName);
					int rowcount=8;
					//sheet.Cells[9,3].Value = dataSRName.Tables[0].Rows[0]["Name"];
			for (int j=0;j<dataSRName.Tables[0].Rows.Count;j++)
			{						
				string State2 = dataSRName.Tables[0].Rows[j]["StateId"].ToString();
						
				string sqlcount3 = GetsqlITOornot(State2);
				dataSRCount3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount3);
				rowcount++;
				sheet.Cells[rowcount,3].Value = dataSRName.Tables[0].Rows[j]["Name"];
				string rowcountName = dataSRName.Tables[0].Rows[j]["Name"].ToString();
				//added after talking to gloria about CM name
				if (rowcountName == "Outlying Areas") 
					sheet.Cells[rowcount,3].Value = "CM - Outlying Areas";
				//this datasrcount dataset gives all states in the region as a whole string to check
				//if it has any Clinics
				if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)//included now
				{
					//here check if this state has any clinics
					string sqlcount1 = GetSqlCount(State2,false);//sqlITO = GetSqlITO(State2[0]);
					dataSRCount1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount1);
					if (dataSRCount1.Tables[0].Rows[0][0] != DBNull.Value)//Means this state has Clinics there and we need the count for the clinics
					{
						sqlcount2 = GetSqlCount(State2,false);
						dataSRCount2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount2);
						//its wrong since its hard coded
						sheet.Cells[rowcount,4].Value = dataSRCount2.Tables[0].Rows[0]["TotalCount"];
						StateTotClinics = Convert.ToInt32(dataSRCount2.Tables[0].Rows[0]["TotalCount"].ToString());
						RegionTotClinics += StateTotClinics;						
					}
                     
				}
				else //added 03/30 2:40 pm
				{
				sqlcount2 = GetSqlCount(State2,true);//To get the count of LAs(not clinics) 
				dataSRCount2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount2);
				sheet.Cells[rowcount,4].Value = dataSRCount2.Tables[0].Rows[0]["TotalCount"];
				StateTot = Convert.ToInt32(dataSRCount2.Tables[0].Rows[0]["TotalCount"].ToString());
				//To give borders
				for (int m=3;m<5;m++)
				    {
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
				    }
				//added now for filling out borders for blanks
				for (int m=3;m<5;m++)
				   {
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
				   }
			   }//end of else part to show all the values in col 4 for regions with no clinics
				if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
				{					
					sqlcount2 = GetSqlCount(State2,true);//To get the count of LAs(not clinics) 
					dataSRCount2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount2);
					sheet.Cells[rowcount,5].Value = dataSRCount2.Tables[0].Rows[0]["TotalCount"];
                    if (dataSRCount2.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
					    StateTot = Convert.ToInt32(dataSRCount2.Tables[0].Rows[0]["TotalCount"].ToString());
					//To give borders
					for (int m=3;m<6;m++)
					{
						sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
						sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
						sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
						sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
					}
					//added now for filling out borders for blanks
					for (int m=3;m<6;m++)
					{
						sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
						sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
						sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
						sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
					}
				}

						RegionTot += StateTot;
												
						rowcount = rowcount+1;
						if (dataSRCount3.Tables[0].Rows[0][0] != DBNull.Value)//This state has ITO's
						{												
							string sqlcount4 = GetsqlITOAgencyIds(State2);
							dataSRCount4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount4);
							for (int k=0;k<dataSRCount4.Tables[0].Rows.Count;k++)
							{
								string sqlcount5 = GetsqlITONames(dataSRCount4.Tables[0].Rows[k]["Agencyparent"].ToString());
								dataSRCount5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount5);
								sheet.Cells[rowcount+k,3].Value = "  " + dataSRCount5.Tables[0].Rows[0]["STATE"] +" " + dataSRCount5.Tables[0].Rows[0]["NAME1"];
                                //CR 2511
                                sheet.Cells[rowcount + k, 3].Format.WrapText=1;
                        //checks whether this ITO has clinics or not
                        string sqlcount7 = GetsqlITOcheck(dataSRCount4.Tables[0].Rows[k]["Agencyparent"].ToString(),true);
								dataSRCount7 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount7);
								if (dataSRCount7.Tables[0].Rows[0][0] != DBNull.Value)//this has clinics
								{
									string sqlcount6 = GetsqlITOCount(dataSRCount4.Tables[0].Rows[k]["Agencyparent"].ToString());
									dataSRCount6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount6);
                                ITOTot = Convert.ToInt32(dataSRCount6.Tables[0].Rows[0]["Count"].ToString());
                            //CR 2511
                            if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                            {
                                sheet.Cells[rowcount + k, 5].Value = dataSRCount6.Tables[0].Rows[0]["Count"];
                                for (int m = 3; m < 6; m++)
                                {
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                }
                                for (int m = 3; m < 6; m++)
                                {
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                }
                            }

                            else
                            {
                                sheet.Cells[rowcount + k, 4].Value = dataSRCount6.Tables[0].Rows[0]["Count"];

                                for (int m = 3; m < 5; m++)
                                {
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                }
                                for (int m = 3; m < 5; m++)
                                {
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                    sheet.Cells[rowcount + k + 1, m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                }
                            }
								}
								sqlcount7 = GetsqlITOcheck(State2,false);
								dataSRCount7 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount7);
								if (dataSRCount7.Tables[0].Rows[0][0] != DBNull.Value)
								{
									string sqlcount6 = GetsqlITOCount(dataSRCount4.Tables[0].Rows[k]["Agencyparent"].ToString());
									dataSRCount6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount6);
									sheet.Cells[rowcount+k,4].Value =dataSRCount6.Tables[0].Rows[0]["Count"] ;
									ITOTotClinics = Convert.ToInt32(dataSRCount6.Tables[0].Rows[0]["Count"].ToString());
									for (int m=3;m<5;m++)
									{
										sheet.Cells[rowcount+k,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
										sheet.Cells[rowcount+k,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
										sheet.Cells[rowcount+k,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
										sheet.Cells[rowcount+k,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
									}
									for (int m=3;m<5;m++)
									{
										sheet.Cells[rowcount+k+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
										sheet.Cells[rowcount+k+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
										sheet.Cells[rowcount+k+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
										sheet.Cells[rowcount+k+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
									}
								}
								RegionTot += ITOTot;
								RegionTotClinics += ITOTotClinics;
							}
							
							rowcount=rowcount+dataSRCount4.Tables[0].Rows.Count;						
							
						}
						//RegionTotClinics += StateTotClinics;
						//RegionTot += ITOTot;
									
					}//end of for loop
								
			if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
			{	
				switch (regionId.ToString())
				{
					case "-8":  sheet.Cells[rowcount+1,3].Value = "NERO REGIONAL TOTAL";break;
					case "-7":  sheet.Cells[rowcount+1,3].Value = "MARO REGIONAL TOTAL";break;
					case "-6":  sheet.Cells[rowcount+1,3].Value = "SERO REGIONAL TOTAL";break;
					case "-5":  sheet.Cells[rowcount+1,3].Value = "MWRO REGIONAL TOTAL";break;
					case "-4":  sheet.Cells[rowcount+1,3].Value = "SWRO REGIONAL TOTAL";break;
					case "-3":  sheet.Cells[rowcount+1,3].Value = "MPRO REGIONAL TOTAL";break;
					case "-2":  sheet.Cells[rowcount+1,3].Value = "WRO REGIONAL TOTAL";break;
				}
				
				/////				
				sheet.Cells[rowcount+1,4].Value = RegionTotClinics;
				sheet.Cells[rowcount+1,5].Value = RegionTot;
				//Borders
				for (int m=3;m<6;m++)
				{
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
				}
				for (int m=3;m<6;m++)
				{
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
				}
				sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,rowcount+5,9); 	
			}
			else 
			{
				switch (regionId.ToString())
				{
					case "-8":  sheet.Cells[rowcount+1,3].Value = "NERO REGIONAL TOTAL";break;
					case "-7":  sheet.Cells[rowcount+1,3].Value = "MARO REGIONAL TOTAL";break;
					case "-6":  sheet.Cells[rowcount+1,3].Value = "SERO REGIONAL TOTAL";break;
					case "-5":  sheet.Cells[rowcount+1,3].Value = "MWRO REGIONAL TOTAL";break;
					case "-4":  sheet.Cells[rowcount+1,3].Value = "SWRO REGIONAL TOTAL";break;
					case "-3":  sheet.Cells[rowcount+1,3].Value = "MPRO REGIONAL TOTAL";break;
					case "-2":  sheet.Cells[rowcount+1,3].Value = "WRO REGIONAL TOTAL";break;
				}
				
				sheet.Cells[rowcount+1,4].Value = RegionTot;

				//Borders
				for (int m=3;m<5;m++)
				{
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
				}
				for (int m=3;m<5;m++)
				{
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					sheet.Cells[rowcount+1,m].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);						
				}
				sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,rowcount+5,9); 	
			}

            //For US Total last sheet
            //sheet = xlApp.Worksheets[71];
            sheet = xlApp.Worksheets[(int)SheetType.USTotal];
            sheet.Cells[3, 2].Value = "WOMEN,INFANTS AND CHILDREN (WIC) LOCAL AGENCY/CLINIC DIRECTORY FOR " + monthName[System.DateTime.Today.Month - 1] + " " + System.DateTime.Today.Day.ToString() + ", " + System.DateTime.Today.Year.ToString();
            switch (regionId.ToString())
            {
                case "-8":
                    if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                    { sheet.Cells[9, 4].Value = RegionTotClinics; sheet.Cells[9, 5].Value = RegionTot; }
                    else { sheet.Cells[9, 5].Value = RegionTot; }
                    break;
                case "-7":
                    if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                    { sheet.Cells[11, 4].Value = RegionTotClinics; sheet.Cells[11, 5].Value = RegionTot; }
                    else { sheet.Cells[11, 5].Value = RegionTot; }
                    break;
                case "-6":
                    if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                    { sheet.Cells[13, 4].Value = RegionTotClinics; sheet.Cells[13, 5].Value = RegionTot; }
                    else { sheet.Cells[13, 5].Value = RegionTot; }
                    break;
                case "-5":
                    if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                    { sheet.Cells[15, 4].Value = RegionTotClinics; sheet.Cells[15, 5].Value = RegionTot; }
                    else { sheet.Cells[15, 5].Value = RegionTot; }
                    break;
                case "-4":
                    if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                    { sheet.Cells[17, 4].Value = RegionTotClinics; sheet.Cells[17, 5].Value = RegionTot; }
                    else { sheet.Cells[17, 5].Value = RegionTot; }
                    break;
                case "-3":
                    if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                    { sheet.Cells[19, 4].Value = RegionTotClinics; sheet.Cells[19, 5].Value = RegionTot; }
                    else { sheet.Cells[19, 5].Value = RegionTot; }
                    break;
                case "-2":
                    if (dataSRCount.Tables[0].Rows[0]["TotalCount"] != DBNull.Value)
                    { sheet.Cells[21, 4].Value = RegionTotClinics; sheet.Cells[21, 5].Value = RegionTot; }
                    else { sheet.Cells[21, 5].Value = RegionTot; }
                    break;
            }

            RegionTot = 0;//Reset for next region
			RegionTotClinics = 0;//Reset for next region clinics	
			
		}//end of processtotals method

		public virtual void processlisting(SAWorksheet sheet,SAExcelApplication xlApp, int regionId)
		{			
			string StateName = "select StateId,Name from tstate where regionid  = '"+regionId+"'";
			dataSRName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, StateName);
			DataTable dtSRName = dataSRName.Tables[0];
			int rowcount=10;
                
			for (int j=0;j<dataSRName.Tables[0].Rows.Count;j++)
			{
				string State2 = dataSRName.Tables[0].Rows[j]["StateId"].ToString();
				string sqlcount3 = GetsqlITOornot(State2);
				dataSRCount3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount3);
				rowcount++;
				sheet.Cells[rowcount,6].Value = dataSRName.Tables[0].Rows[j]["Name"];
				sheet.Cells[rowcount,6].Format.Font.Bold = 1;
				sheet.Cells[rowcount,6].Format.Font.Underline = SAXlUnderlineStyle.saxlSingleUnderline;
				//sheet.Cells[rowcount,6].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				
				string rowcountName = dataSRName.Tables[0].Rows[j]["Name"].ToString();
				if (rowcountName == "Outlying Areas") 
					sheet.Cells[rowcount,6].Value = "CM - Outlying Areas";	
					
				//rowcount = rowcount+1;
				if (dataSRCount3.Tables[0].Rows[0][0] != DBNull.Value)//This state has ITO's
				{
					string sqlcount4 = GetsqlITOAgencyIds(State2);
					dataSRCount4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount4);
					for (int k=0;k<dataSRCount4.Tables[0].Rows.Count;k++)
					{
						string sqlcount5 = GetsqlITONames(dataSRCount4.Tables[0].Rows[k]["Agencyparent"].ToString());
						dataSRCount5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlcount5);
						sheet.Cells[rowcount+1+k,6].Value = " " + dataSRCount5.Tables[0].Rows[0]["STATE"] +" " + dataSRCount5.Tables[0].Rows[0]["NAME1"];						
					}
					rowcount=rowcount+dataSRCount4.Tables[0].Rows.Count;
				}
					
			}		
	sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,rowcount+9,10); 
		}

		private string GetsqlITOornot(string State2)
		{
			StringBuilder sql = new StringBuilder(@"
select distinct C.Agencyid 
from 
TAGency A 
left join 
(
select case when B.Status = 'Y' then B.agencyid else NULL end Agencyid from 
(
select  distinct A.agencyid,--A.name ,
CASE WHEN PW.CYMonthEnd < LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'N' ELSE 'Y' END AS Status
 from tagency A 
--inner join TAgency_Program_Form TPF ON A.AgencyId = TPF.AgencyId 
INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
			FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
			ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
INNER JOIN TState ST ON A.StateId = ST.StateId
INNER JOIN TRegion R ON ST.RegionId = R.RegionId 
where A.stateid = $State2$ AND PW.PROGRAMID = 'WIC' --and AT.agencytypeid = 'sa'-- AND TPF.FORMID='648' 
and A.agencyparent like '__990__' 
group by A.agencyid ,PW.CYMonthEnd --,A.name 
) 
B 
) C 
on A.Stateid = $State2$ --A.agencyPARENT like '$State2$%' commented due to the error
--where A.agencyid like '$State2$%' commented due to the error
ORDER BY C.AGENCYID DESC ");
			sql.Replace("$State2$",State2);
			return sql.ToString();
		}

		//Sql to get actual ITo agencyids in asc order:
		private string GetsqlITOAgencyIds(string State2)
		{
			StringBuilder sql = new StringBuilder(@"SELECT distinct B.AGENCYPARENT--,B.AGENCYID  
FROM 
(
SELECT   A.NAME, CASE WHEN A.STATUS = 'Y' THEN A.AGENCYID ELSE NULL END AGENCYID,A.AGENCYPARENT 
FROM 
(
select  distinct A.agencyid,
A.name ,A.AGENCYPARENT ,
CASE WHEN PW.CYMonthEnd < LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'N' ELSE 'Y' END AS Status
 from tagency A 
INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
			FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
			ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
 INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
INNER JOIN TState ST ON A.StateId = ST.StateId
INNER JOIN TRegion R ON ST.RegionId = R.RegionId 
where A.stateid = $State2$ AND PW.PROGRAMID = 'WIC' --and AT.agencytypeid = 'la'-- 
and A.agencyparent like '__990__' 
group by A.agencyid ,
PW.CYMonthEnd ,A.name ,A.AGENCYPARENT 
) A 
GROUP BY A.NAME,A.AGENCYID,
A.STATUS,A.AGENCYPARENT 
HAVING AGENCYID <> AGENCYPARENT 
) B 
WHERE B.AGENCYID IS NOT NULL  ");
			sql.Replace("$State2$",State2);
			return sql.ToString();
		}

		//Sql to get ITo Names as per WIC LAD directory to get parent names of ITo agencyids in asc order:
		private string GetsqlITONames(string ITOAgencyId)
		{
			StringBuilder sql = new StringBuilder(@"SELECT A.STATE,case when CHARINDEX(',', A.NAME )>0 then substring(A.NAME,0,charindex(',', A.NAME)) else A.NAME end NAME1 
FROM TAGENCY A WHERE A.AGENCYID = '$ITOAgencyId$'");
			sql.Replace("$ITOAgencyId$",ITOAgencyId);
			return sql.ToString();
		}

		//Sql to get ITO count
		private string GetsqlITOCount(string ITOAgencyId)
		{
			StringBuilder sql = new StringBuilder(@"SELECT distinct B.AGENCYPARENT,count(B.agencyid) Count
FROM 
(
SELECT   A.AGENCYPARENT, A.NAME, CASE WHEN A.STATUS = 'Y' THEN A.AGENCYID ELSE NULL END AGENCYID
FROM 
(
select  distinct A.agencyid,
A.name ,A.AGENCYPARENT ,
CASE WHEN PW.CYMonthEnd < LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'N' ELSE 'Y' END AS Status
 from tagency A 
INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
			FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
			ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
 INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
INNER JOIN TState ST ON A.StateId = ST.StateId
INNER JOIN TRegion R ON ST.RegionId = R.RegionId 
where --A.stateid = 23 AND 
PW.PROGRAMID = 'WIC' --and AT.agencytypeid = 'la'-- 
and A.agencyparent like '__990__' 
group by A.agencyid ,
PW.CYMonthEnd ,A.name ,A.AGENCYPARENT 
) A 
GROUP BY A.NAME,A.AGENCYID,
A.STATUS,A.AGENCYPARENT 
HAVING AGENCYID <> AGENCYPARENT and len(a.agencyid) = 10 
and A.agencyparent = '$ITOAgencyId$' --to get clinic put > 10
) 
B 
WHERE B.AGENCYID IS NOT NULL 
group by b.agencyparent 
");
			sql.Replace("$ITOAgencyId$",ITOAgencyId);
			return sql.ToString();
		}
		//Sql to check the ITO agencyids whether they have any clinics or not
		private string GetsqlITOcheck(string State2,bool IsClinic)
		{
			StringBuilder sql = new StringBuilder(@"select sum(c.count) Count from 
(
SELECT distinct B.AGENCYPARENT,count(B.agencyid) Count
FROM 
(
SELECT   A.AGENCYPARENT, A.NAME, CASE WHEN A.STATUS = 'Y' THEN A.AGENCYID ELSE NULL END AGENCYID
FROM 
(
select  distinct A.agencyid,
A.name ,A.AGENCYPARENT ,
CASE WHEN PW.CYMonthEnd < LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'N' ELSE 'Y' END AS Status
 from tagency A 
INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
			FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
			ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
 INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
INNER JOIN TState ST ON A.StateId = ST.StateId
INNER JOIN TRegion R ON ST.RegionId = R.RegionId 
where A.agencyid like '$State2$%' --commented due to the error 
--A.stateid = $State2$ 
AND PW.PROGRAMID = 'WIC' --and AT.agencytypeid = 'la'-- 
and A.agencyparent like '__990__' 
group by A.agencyid ,
PW.CYMonthEnd ,A.name ,A.AGENCYPARENT 
) A 
GROUP BY A.NAME,A.AGENCYID,
A.STATUS,A.AGENCYPARENT 
HAVING AGENCYID <> AGENCYPARENT and len(a.agencyid) $Length$ --= 10 --to get clinic put > 10
) 
B 
WHERE B.AGENCYID IS NOT NULL 
group by b.agencyparent 
) C  ");
			sql.Replace("$State2$",State2);
			if (IsClinic == false)
				sql.Replace("$Length$",">10");
			else sql.Replace("$Length$","=10");
			
			return sql.ToString();
		}


		//Sql to get the Count of Clinics and LAs for Total page CR 2511 Added TClinicWhen
		private string GetSqlCount(string State2,bool IsClinic)//string timeStr, string location, string CYMonthStart,string CYMonthEnd,string ProgramId)
		{
			StringBuilder sql = new StringBuilder(@"Select Sum(C.CountYes) TotalCount from 
(
Select B.LocalAgencyId,count(B.LocalAgencyId) CountYes from 
(SELECT DISTINCT  
A.AgencyId LocalAgencyId, NULL ClinicId, A.Name Name, 
--A.Address1 Address, 
                         A.City City, A.State State, 
                         CASE WHEN PW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
                         A.StateId StateId,  R.RegionId RegionId
                         FROM dbo.TAgency A 
                         INNER JOIN TAgency PARENT ON A.AgencyParent = PARENT.AgencyId
                         -- INNER JOIN TAgency_Program_Form TPF ON PARENT.AgencyId = TPF.AgencyId -- SA 
                         INNER JOIN TAgency_Program_Form TPF ON TPF.AgencyId in (select Agencyid from TAgency TA where TA.AgencyParent = tpf.AgencyId and TPF.ProgramId = 'WIC'AND TPF.FormId = '648' )
                         INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
                         INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
									FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
									ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
						 INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
                         INNER JOIN TState ST ON PARENT.StateId = ST.StateId
                         INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
                         WHERE AT.AgencyTypeId = 'LA' AND PW.ProgramId = 'WIC' 
                         -- AND TPF.ProgramId = 'WIC' AND TPF.FormId = '648' 
                         and A.stateid in ($State2$) --('09','23','25','33','36','44','50') 
--('10','11','24','34','42','43','51','52','54') 

and A.agencyid not like '__990%' 
UNION
                         SELECT 
C.ClinicId LocalAgencyId, 
--Substring(C.ClinicId,0,11) AgencyId, 
Substring(C.ClinicId,11,25) ClinicId, Substring(C.ClinicId,11,25) Name,
                       
                         C.City City, C.State State, 
                         CASE WHEN CW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
                         C.StateId StateId, R.RegionId RegionId
                         FROM dbo.TClinic C 
                         INNER JOIN TClinicWhen CW ON C.ClinicId=CW.ClinicId
                         INNER JOIN TAgency A ON C.ClinicParent = A.AgencyId 
                         INNER JOIN TAgency_Program_Form TPF on A.AGENCYParent  = TPF.AGENCYID AND TPF.FORMID = '648' 
                         INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
						 INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
									FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
									ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
                         INNER JOIN TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
                         INNER JOIN TState ST ON A.StateId = ST.StateId
                         INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
                         WHERE AT.AgencyTypeId = 'LA' AND PW.ProgramId = 'WIC' 
                       and A.stateid in ($State2$) --('09','23','25','33','36','44','50')  
and A.agencyid not like '__990%'  
) B 
group by B.Status,B.LocalAgencyId 
having B.Status = 'Y' and len(B.LocalAgencyId) $Length$ --'> 10'
								   ) C");

			sql.Replace("$State2$",State2);
			if (IsClinic == false)
			sql.Replace("$Length$",">10");
			else sql.Replace("$Length$","=10");								 
			
			return sql.ToString();
		}



        //Sql to get data for NON ITOs: CR 2511 Added TClinicWhen
        private string GetSql(string State1)//string timeStr, string location, string CYMonthStart,string CYMonthEnd,string ProgramId)
		{
			StringBuilder sql = new StringBuilder(@"
		SELECT DISTINCT  Substring(A.AgencyId,1,2) L1, Substring(A.AgencyId,3,3) L2,Substring(A.AgencyId,6,2) L3,Substring(A.AgencyId,8,3) L4,
       A.AgencyId LocalAgencyId, NULL ClinicId, A.Name Name, 
		case when CHARINDEX(',', A.Address1 )>0 then substring(A.Address1,0,charindex(',', A.Address1 )) else A.Address1 end Address1,
		case when CHARINDEX(',', A.Address1)>0 then substring(A.Address1,CHARINDEX(',', A.Address1 )+2,35) else '' end Address2,
		--A.Address1 Address, 
	A.City City, A.State State, Substring(A.Zip,1,5) Z1,Substring(A.Zip,6,4) Z2,
A.Zip Zip,Substring(A.PhoneNumber,1,3) P1,Substring(A.PhoneNumber,4,3) P2,Substring(A.PhoneNumber,7,4) P3,
  A.PhoneNumber PhoneNumber, 
	CASE WHEN PW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
	A.StateId StateId,  R.RegionId RegionId
	FROM dbo.TAgency A 
	INNER JOIN TAgency PARENT ON A.AgencyParent = PARENT.AgencyId
    INNER JOIN TAgency_Program_Form TPF ON TPF.AgencyId in (select Agencyid from TAgency TA where TA.AgencyParent = tpf.AgencyId and TPF.ProgramId = 'WIC'AND TPF.FormId = '648' )
    INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
	INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
				FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
				ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
	INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 																																																																							  INNER JOIN TState ST ON PARENT.StateId = ST.StateId
   INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
	 WHERE AT.AgencyTypeId = 'LA' AND PW.ProgramId = 'WIC'  
	and A.agencyid like '$State1$%' and A.agencyid not like '__990%'
		UNION
	SELECT Substring(C.ClinicId,1,2) L1,Substring(C.ClinicId,3,3) L2,Substring(C.ClinicId,6,2) L3,Substring(C.ClinicId,8,3) L4,
Substring(C.ClinicId,0,11) AgencyId, Substring(C.ClinicId,11,25) ClinicId, Substring(C.ClinicId,11,25) Name,
	C.Name Address1, C.Address Address2,
	  C.City City, C.State State, Substring(C.Zip,1,5) Z1,Substring(C.Zip,6,4) Z2,
C.Zip Zip, Substring(C.PhoneNumber,1,3) P1,Substring(C.PhoneNumber,4,3) P2,Substring(C.PhoneNumber,7,4) P3,
C.PhoneNumber PhoneNumber, 
	CASE WHEN CW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
	C.StateId StateId, R.RegionId RegionId
	FROM dbo.TClinic C 
    INNER JOIN TClinicWhen CW ON C.ClinicId=CW.ClinicId
	 INNER JOIN TAgency A ON C.ClinicParent = A.AgencyId 
INNER JOIN TAgency_Program_Form TPF on A.AGENCYParent  = TPF.AGENCYID AND TPF.FORMID = '648' 
	   INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
	INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
				FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
				ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
	 INNER JOIN TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId  
INNER JOIN TState ST ON A.StateId = ST.StateId 							
INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
     WHERE AT.AgencyTypeId = 'LA' AND PW.ProgramId = 'WIC'  
		and A.agencyid like '$State1$%' and A.agencyid not like '__990%'
		ORDER BY STATUS DESC");

			sql.Replace("$State1$",State1);					
			return sql.ToString();
		}

        //Sql to get data for ITOs:CR 2511 Added TClinicWhen
        private string GetSqlITO(string State1)//string timeStr, string location, string CYMonthStart,string CYMonthEnd,string ProgramId)
		{
			StringBuilder sql = new StringBuilder(@"
		SELECT DISTINCT  
Substring(A.AgencyId,1,2) L1, Substring(A.AgencyId,3,3) L2,Substring(A.AgencyId,6,2) L3,Substring(A.AgencyId,8,3) L4,
A.AgencyId LocalAgencyId, NULL ClinicId, A.Name, 
case when CHARINDEX(',', A.Address1 )>0 then substring(A.Address1,0,charindex(',', A.Address1 )) else A.Address1 end Address1,
case when CHARINDEX(',', A.Address1)>0 then substring(A.Address1,CHARINDEX(',', A.Address1 )+2,35) else '' end Address2,
--A.Address1 Address, 
                         A.City City, A.State State, 
Substring(A.Zip,1,5) Z1,Substring(A.Zip,6,4) Z2,A.Zip Zip,  
Substring(A.PhoneNumber,1,3) P1,Substring(A.PhoneNumber,4,3) P2,Substring(A.PhoneNumber,7,4) P3,
A.PhoneNumber PhoneNumber, 
                         CASE WHEN PW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
                         A.StateId StateId,  R.RegionId RegionId
                         FROM dbo.TAgency A 
                         INNER JOIN TAgency PARENT ON A.AgencyParent = PARENT.AgencyId
                         INNER JOIN TAgency_Program_Form TPF ON TPF.AgencyId in (select Agencyid from TAgency TA where TA.AgencyParent = tpf.AgencyId and TPF.ProgramId = 'WIC'AND TPF.FormId = '648' )
                         INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
						 INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
									FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
									ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
                         INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
                         INNER JOIN TState ST ON PARENT.StateId = ST.StateId
                         INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
                         WHERE AT.AgencyTypeId = 'LA' AND PW.ProgramId = 'WIC'  
                         and A.agencyid like '$State1$%' and A.agencyid like '__990%'
						 UNION
                         SELECT 
Substring(C.ClinicId,1,2) L1,Substring(C.ClinicId,3,3) L2,Substring(C.ClinicId,6,2) L3,Substring(C.ClinicId,8,3) L4,
Substring(C.ClinicId,0,11) AgencyId, Substring(C.ClinicId,11,25) ClinicId, Substring(C.ClinicId,11,25) Name,
                         C.Name Address1, C.Address Address2,
                         C.City City, C.State State, 
Substring(C.Zip,1,5) Z1,Substring(C.Zip,6,4) Z2,
C.Zip Zip,Substring(C.PhoneNumber,1,3) P1,Substring(C.PhoneNumber,4,3) P2,Substring(C.PhoneNumber,7,4) P3,
 C.PhoneNumber PhoneNumber, 
                         CASE WHEN CW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
                         C.StateId StateId, R.RegionId RegionId
                         FROM dbo.TClinic C 
                         INNER JOIN TClinicWhen CW ON C.ClinicId=CW.ClinicId
                         INNER JOIN TAgency A ON C.ClinicParent = A.AgencyId 
INNER JOIN TAgency_Program_Form TPF on A.AGENCYParent  = TPF.AGENCYID AND TPF.FORMID = '648' 
                         INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
 						 INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
									FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
									ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
                        INNER JOIN TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId
                         INNER JOIN TState ST ON A.StateId = ST.StateId
                         INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
                         WHERE AT.AgencyTypeId = 'LA' AND PW.ProgramId = 'WIC' 
                       and A.agencyid like '$State1$%' and A.agencyid like '__990%'
ORDER BY STATUS DESC");

			sql.Replace("$State1$",State1);				
			return sql.ToString();
		}

        //Sql to get data for Arizona ITOs:CR 2511 Added TClinicWhen
        //Here we need a separate sql for this state's ITO since the ITO's need to show the title for the parent agencyid.
        private string GetSqlITOArizona(string State1)//string timeStr, string location, string CYMonthStart,string CYMonthEnd,string ProgramId)
		{
			StringBuilder sql = new StringBuilder(@"
		SELECT DISTINCT  
Substring(A.AgencyId,1,2) L1, Substring(A.AgencyId,3,3) L2,Substring(A.AgencyId,6,2) L3,Substring(A.AgencyId,8,3) L4,
A.AgencyId LocalAgencyId, A.Agencyparent,NULL ClinicId, A.Name Name, 
case when CHARINDEX(',', A.Address1 )>0 then substring(A.Address1,0,charindex(',', A.Address1 )) else A.Address1 end Address1,
case when CHARINDEX(',', A.Address1)>0 then substring(A.Address1,CHARINDEX(',', A.Address1 )+2,35) else '' end Address2,
--A.Address1 Address, 
                         A.City City, A.State State, 
Substring(A.Zip,1,5) Z1,Substring(A.Zip,6,4) Z2,A.Zip Zip,  
 Substring(A.PhoneNumber,1,3) P1,Substring(A.PhoneNumber,4,3) P2,Substring(A.PhoneNumber,7,4) P3,A.PhoneNumber PhoneNumber, 
                         CASE WHEN PW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
                         A.StateId StateId,  R.RegionId RegionId
                         FROM dbo.TAgency A 
                         INNER JOIN TAgency PARENT ON (A.AGENCYPARENT IS NULL OR A.AgencyPARENT = PARENT.AgencyId ) 
                         INNER JOIN TAgency_Program_Form TPF ON TPF.AgencyId in (select Agencyid from TAgency TA where TA.AgencyParent = tpf.AgencyId and TPF.ProgramId = 'WIC'AND TPF.FormId = '648' )
                         INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
						 INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
									FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
									ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
                         --INNER JOIN dbo.TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId 
                         INNER JOIN TState ST ON A.StateId = ST.StateId
                         INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
                         WHERE 
--AT.AgencyTypeId = 'LA' AND
 PW.ProgramId = 'WIC'  
                         and A.agencyid like '$State1$%' and A.agencyid  like '__990%' 
						 UNION
      SELECT Substring(C.ClinicId,1,2) L1,Substring(C.ClinicId,3,3) L2,Substring(C.ClinicId,6,2) L3,Substring(C.ClinicId,8,3) L4,
Substring(C.ClinicId,0,11) AgencyId,A.Agencyparent, Substring(C.ClinicId,11,25) ClinicId, Substring(C.ClinicId,11,25) Name,
                         C.Name Address1, C.Address Address2,
                         C.City City, C.State State, Substring(C.Zip,1,5) Z1,Substring(C.Zip,6,4) Z2,C.Zip Zip, 
Substring(C.PhoneNumber,1,3) P1,Substring(C.PhoneNumber,4,3) P2,Substring(C.PhoneNumber,7,4) P3,C.PhoneNumber PhoneNumber, 
                         CASE WHEN CW.CYMonthEnd >= LEFT(CONVERT(VARCHAR(50), d2i.dbo.FGetEasternTime(), 112), 6) THEN 'Y' ELSE 'N' END AS Status, 
                         C.StateId StateId, R.RegionId RegionId
                         FROM dbo.TClinic C 
                        INNER JOIN TClinicWhen CW ON C.ClinicId=CW.ClinicId
                         INNER JOIN TAgency A ON C.ClinicParent = A.AgencyId 
INNER JOIN TAgency_Program_Form TPF on A.AGENCYParent  = TPF.AGENCYID AND TPF.FORMID = '648' 
                         INNER JOIN TAgency_ProgramWhen PW ON A.AgencyId = PW.AgencyId 
						 INNER JOIN (SELECT AgencyId, ProgramId, MAX(CYMonthStart) AS maxCYMonthStart 
									FROM TAgency_ProgramWhen GROUP BY AgencyId, ProgramId) T 
									ON PW.AgencyId = T.AgencyId AND PW.ProgramId=T.ProgramId AND PW.CYMonthStart=T.maxCYMonthStart
                         --INNER JOIN TAgency_AgencyType AT ON PW.AgencyId = AT.AgencyId
                         INNER JOIN TState ST ON A.StateId = ST.StateId
                         INNER JOIN TRegion R ON ST.RegionId = R.RegionId                         
                         WHERE 
--AT.AgencyTypeId = 'LA' AND 
PW.ProgramId = 'WIC' 
                       and A.agencyid like '$State1$%' and A.agencyid  like '__990%'
ORDER BY STATUS DESC");

			sql.Replace("$State1$",State1);
						
			return sql.ToString();
		}		
		
		public void SetFooter(SAWorksheet sheet)
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.RightFooter = "&8Page &P of &N";
		}
				
		protected override void GetTimeList() 
		{		
		}

		protected override void GetLocationList() 
		{		
		}		
	}
}
