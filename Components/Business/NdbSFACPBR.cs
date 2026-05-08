/*
 * SFACPBR
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSFACPBR.cs 2     6/05/13 3:06p Jshi $
 * CN School Food Authority (SFA) Certification for Perf Base - Uploaded Data Output report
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
    #region Class NdbSFACPBR Summary
    /// <summary>
    /// Summary description CER 1928
    /// Requirement  : CN School Food Authority (SFA) Certification for Perf Base - Uploaded Data Output report
    /// Created By  : Shanyu Zheng 
    /// 
    /// </summary>
    #endregion

    public class NdbSFACPBR : NdbReport
    {
        string year;
        string FYHeader;
        string reportDate, reportTime;
        bool isQuarter;
        protected int quarter;
        protected int sheetNumber;


        protected int beginCyMonth;
        protected int endCyMonth;       
        bool ndata = false;		//if no data for selected criteria
        
        int it = 0;		//step count
        private string[] regionName = { "NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN", "DOD"};

        public NdbSFACPBR()
        {
            this.ReportName = "SFACPBR";
        }

        public override SAExcelApplication GenerateWorkBook()
        {
           
            FYHeader = "FISCAL YEAR " + year;

            xlApp = new SAExcelApplication();

            if (isQuarter)
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SFACPBRQuarter.xls", false);
            }
            else
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SFACPBRYear.xls", false);
            }
            string location = this.LocationIn.Split(new Char[] { ',' })[0];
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
                for (int l = -8; l < 0; l++)
                {
                    ShowData(l.ToString(), beginCyMonth, endCyMonth);
                    ndata = false;
                }

                ndata = false;
                ShowData("0", beginCyMonth,endCyMonth);	//US total
            }

            else if (location.Equals("0"))
            {
                ShowData("0", beginCyMonth, endCyMonth);		//US total
            }
            else 

            {
                /**********
                 Region/State
                ***********/
                //
                //	Process the selected individual state
                //

                ShowData(location, beginCyMonth, endCyMonth); //State and regional total only
                ndata = false;
                ShowData("0", beginCyMonth,endCyMonth);		//US total
            }
            return xlApp;
        }


        //the data for page format
        private DataSet GetPage(string location)
        {
            StringBuilder sql = new StringBuilder(@" 
				SELECT stateid, Shortname,regionID FROM TState where $LOCATION$");

            if (Convert.ToInt32(location) > 0)
                sql.Replace("$LOCATION$", "STATEID = " + location.ToString());
            else
                sql.Replace("$LOCATION$", "REGIONID = " + location.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //get STATE data
        //if isQuarter=true, then we will get individual month records, it will show the values of both three months which belong to the selected quarter and the selected quarter.
        //if isQuarter=false, then we will get Quarterly records, it will show the values of four quarters and selected year.
        /*
         Rpt SFACPBR - display the total number of SFAs, "Y", "N" and "O" as reported on the last month of each quarter: Dec, Mar, June, and Sept.  
         FY Total will be the Sept data.
         For examples:
         FY13 Q1 = Data as of 12/31/12
         FY13 Q2 = Data as of 3/31/13
         FY13 Q3 = Data as of 6/30/13
         FY13 Q4 = Data as of 9/30/13
         FY2013 = Data as of 9/30/13
        */
        private DataSet GetData(string location, int beginCymonth, int endCymonth, bool isQuarter)
        {
            StringBuilder sql;
            //if the time tree selects Quarter
            if(isQuarter)
            {
                sql= new StringBuilder(@"
			     select ElementId, CYMonth,Sum(cellvalue) as cellvalue, TS.StateID
                 from S2..TMeasure126  TM
                 inner join TAgency  TA
                 on TM.AgencyId=TA.AgencyId 
                 inner join TState TS
                 on TS.StateId=TA.StateID
                 where ElementId in (126501,126001,126004,126007,126502,126002,126005,126008,126503,126003,126006,126009)
                      and TM.CYMonth between $beginCM$ and $endCM$ $LO$
                 group by TS.StateId, CYMonth, ElementId                 
                 order by TS.StateId
			    ");
            }
            //if the time selects year
            else 
            {
                sql = new StringBuilder(@"
                 select ElementId, FiscalQuarter,Sum(cellvalue) as cellvalue, TS.StateID
                 from S2..TMeasure126  TM
                 inner join TAgency  TA
                 on TM.AgencyId=TA.AgencyId 
                 inner join TState TS
                 on TS.StateId=TA.StateID
                 where ElementId in (126503,126003,126006,126009)
                      and TM.CYMonth between $beginCM$ and $endCM$ $LO$
                group by TS.StateId, FiscalQuarter,ElementID                
                order by TS.StateId, FiscalQuarter                 
                 ");
            }
            
            if (location == "ALL")
                sql.Replace("$LO$", "");
            else if (Convert.ToInt32(location) < 0)	//Region
                sql.Replace("$LO$", " and TS.RegionId = " + location.ToString());
            else	//State
                sql.Replace("$LO$", " and TS.StateId = " + location.ToString());

            sql.Replace("$beginCM$", beginCymonth.ToString());
            sql.Replace("$endCM$", endCymonth.ToString());
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //get regional or US total 
        //if isQuarter=true, then we will get individual month records, it will show the values of both three months which belong to the selected quarter and the selected quarter.
        //if isQuarter=false, then we will get Quarterly records, it will show the values of four quarters and selected year.
        /*
         Rpt SFACPBR - display the total number of SFAs, "Y", "N" and "O" as reported on the last month of each quarter: Dec, Mar, June, and Sept.  
         FY Total will be the Sept data.
         For examples:
         FY13 Q1 = Data as of 12/31/12
         FY13 Q2 = Data as of 3/31/13
         FY13 Q3 = Data as of 6/30/13
         FY13 Q4 = Data as of 9/30/13
         FY2013 = Data as of 9/30/13
        */
        private DataSet GetReData(string location, int beginCymonth, int endCymonth, bool isQuarter)
        {
            StringBuilder sql;
            //if the time tree selects Quarter
            if (isQuarter)
            {
                sql = new StringBuilder(@"
			     select ElementId, Sum(cellvalue) as cellvalue
                 from S2..TMeasure126  TM
                 inner join TAgency  TA
                 on TM.AgencyId=TA.AgencyId 
                 inner join TState TS
                 on TS.StateId=TA.StateID
                 where ElementId in (126501,126001,126004,126007,126502,126002,126005,126008,126503,126003,126006,126009)
                      and TM.CYMonth between $beginCM$ and $endCM$ $LO$
                 group by ElementId 
                                
			    ");
            }
            // if the time tree selects year
            else
            {
                sql = new StringBuilder(@"
                 Select ElementId, Sum(cellvalue) as cellvalue,FiscalQuarter
                 from S2..TMeasure126  TM
                 inner join TAgency  TA
                 on TM.AgencyId=TA.AgencyId 
                 inner join TState TS
                 on TS.StateId=TA.StateID
                 where ElementId in (126503,126003,126006,126009)
                      and TM.CYMonth between $beginCM$ and $endCM$ $LO$
                 group by FiscalQuarter, ElementID  
                 order by FiscalQuarter                                                                  
                 ");
            }
           
            if (location.Equals("0"))
                sql.Replace("$LO$", "");
            else
                sql.Replace("$LO$", "  and TS.RegionId = " + location.ToString());

            sql.Replace("$beginCM$", beginCymonth.ToString());
            sql.Replace("$endCM$", endCymonth.ToString());

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        //show data on pages
        private void ShowData(string location, int beginCymonth, int endCymonth)
        {
            if (!ndata)	//if there is data
            {
                SAWorksheet sheet;
                sheet = createOneSheet();

                // Report Header
                //if time tree selects Quarter
                if (isQuarter)
                {
                    FYHeader = "FY " + year + " Q" + Convert.ToString(quarter);
                    sheet.Cells[3, 2].Value = FYHeader;
                    sheet.Cells[1, 17].Value = reportDate;
                    sheet.Cells[2, 17].Value = reportTime;

                    //set the display text for cells[5,2],[5,6],[5,10],[5,14]
                    // for different quarters
                    if (quarter == 1)
                    {
                        sheet.Cells[5, 2].Value = " Oct " + (Convert.ToInt32(year) - 1).ToString();
                        sheet.Cells[5, 6].Value = " Nov " + (Convert.ToInt32(year) - 1).ToString();
                        sheet.Cells[5, 10].Value = "Dec "+(Convert.ToInt32(year) - 1).ToString();
                        sheet.Cells[5, 14].Value = year + " Q" + Convert.ToString(quarter);
                    }
                    
                    else if (quarter == 2)
                    {
                        sheet.Cells[5, 2].Value = " Jan " + year;
                        sheet.Cells[5, 6].Value = " Feb " + year;
                        sheet.Cells[5, 10].Value = "Mar " + year;
                        sheet.Cells[5, 14].Value ="FY "+ year + " Q" + Convert.ToString(quarter);

                    }
                    else if (quarter == 3)
                    {
                        sheet.Cells[5, 2].Value = " Apr " + year;
                        sheet.Cells[5, 6].Value = " May " + year;
                        sheet.Cells[5, 10].Value = "Jun " + year;
                        sheet.Cells[5, 14].Value ="FY "+ year + " Q" + Convert.ToString(quarter);
                    }
                    else if (quarter == 4)
                    {
                        sheet.Cells[5, 2].Value = " Jul " + year;
                        sheet.Cells[5, 6].Value = " Aug " + year;
                        sheet.Cells[5, 10].Value = "Sep " + year;
                        sheet.Cells[5, 14].Value = "FY " + year + " Q" + Convert.ToString(quarter);
                    }

                }

               // if time tree selects year
                else
                {
                    FYHeader = year;
                    sheet.Cells[3, 2].Value = "FY " + FYHeader;
                    sheet.Cells[1, 21].Value = reportDate;
                    sheet.Cells[2, 21].Value = reportTime;
                    sheet.Cells[5, 2].Value ="FY " + year + " Q1";
                    sheet.Cells[5, 6].Value ="FY "+ year + " Q2";
                    sheet.Cells[5, 10].Value ="FY "+  year+ " Q3";
                    sheet.Cells[5, 14].Value ="FY "+ year + " Q4";
                    sheet.Cells[5, 18].Value ="FY "+ year;
                }
                DataSet dsre;

                if (location.Equals("0"))	//US total
                {                    
                    sheet.Name = "US";
                }
                else
                {

                    DataSet dspage, ds;                    
                    dspage = GetPage(location);		//layout data 
                    DataTable table1 = dspage.Tables[0];
                    int count = table1.Rows.Count;

                    //get state data
                    ds = GetData(location, beginCymonth, endCymonth, isQuarter);	
                    DataTable table2 = ds.Tables[0];	//state data table
                    int count2 = table2.Rows.Count;

                    sheet.Cells[2, 1].Value = "REGION: " + regionName[8 + Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(2))];
                    sheet.Name = regionName[8 + Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(2))];

                    if (count2 == 0)
                    {
                        sheet.Cells[7, 2].Value = "There is no data for the selected criteria.";                        
                        ndata = true;
                        return;
                    }                    
                                     
                    //loop page data
                    for (int i = 0; i < count; i++) 
                    {
                        //filter the data state by state 
                        table2.DefaultView.RowFilter = "StateId = " + table1.Rows[i].ItemArray.GetValue(0).ToString();
                        sheet.Cells[7 + it, 1].Value = (string)table1.Rows[i].ItemArray.GetValue(1);//State shortName                       
                        DataView dv = table2.DefaultView;
                        foreach (DataRowView row in dv)	//loop starts here
                        {
                            string rw = row[0].ToString();
                            int cellvalue = Convert.ToInt32(row[2]);
                            int cyMonth=Convert.ToInt32(row[1]);

                            //Quarterly Report 
                            if (isQuarter)
                            {

                                //126501 for Count of SFAs of first month 
                                if (rw.Equals("126501"))
                                {
                                    sheet.Cells[7 + it, 2].Value = cellvalue;  
                                                                         
                                }
                                //126001 for Count of "Y" of first month 
                                if (rw.Equals("126001"))
                                {
                                    sheet.Cells[7 + it, 3].Value = cellvalue;                                    
                                }
                                //126004 for Count of "N" of first month 
                                if (rw.Equals("126004"))
                                {
                                    sheet.Cells[7 + it, 4].Value = cellvalue;
                                    
                                }
                                //126007 for Count of "O" of first month 
                                if (rw.Equals("126007"))
                                {
                                    sheet.Cells[7 + it, 5].Value = cellvalue;                                    
                                }

                                //126501 for Count of SFAs of second month 
                                if (rw.Equals("126502"))
                                {
                                    sheet.Cells[7 + it, 6].Value = cellvalue;
                                    
                                }
                                //126002 for Count of "Y" of second month 
                                if (rw.Equals("126002"))
                                {
                                    sheet.Cells[7 + it, 7].Value = cellvalue;
                                    
                                }
                                //126005 for Count of "N" of second month 
                                if (rw.Equals("126005"))
                                {
                                    sheet.Cells[7 + it, 8].Value = cellvalue;
                                    
                                }
                                //126008 for Count of "O" of second month 
                                if (rw.Equals("126008"))
                                {
                                    sheet.Cells[7 + it, 9].Value = cellvalue;
                                    
                                }

                                //126503 for Count of SFAs of third month 
                                //it also shows Count of SFAs of the select quarter 
                                if (rw.Equals("126503"))
                                {
                                    sheet.Cells[7 + it, 10].Value = cellvalue;
                                    if (cyMonth == endCymonth)
                                        sheet.Cells[7 + it, 14].Value = cellvalue; 
                                }
                                //126003 for Count of "Y" of third month 
                                //it also shows Count of "Y" of the select quarter
                                if (rw.Equals("126003"))
                                {
                                    sheet.Cells[7 + it, 11].Value = cellvalue;
                                    if (cyMonth == endCymonth)
                                        sheet.Cells[7 + it, 15].Value = cellvalue; 
                                }
                                //126006 for Count of "N" of third month
                                //it also shows Count of "N" of the select quarter
                                if (rw.Equals("126006"))
                                {
                                    sheet.Cells[7 + it, 12].Value = cellvalue;
                                    if (cyMonth == endCymonth)
                                        sheet.Cells[7 + it, 16].Value = cellvalue; 
                                }
                                //126009 for Count of "O" of third month 
                                //it also shows Count of "O" of the select quarter
                                if (rw.Equals("126009"))
                                {
                                    sheet.Cells[7 + it, 13].Value = cellvalue;
                                    if (cyMonth == endCymonth)
                                        sheet.Cells[7 + it, 17].Value = cellvalue; 
                                }
                            }

                            //Yearly Report 
                            else
                            {
                                //get the value for Quarter
                                string sQuarter = row[1].ToString();
                                //we use 126503 for total quarterly value of Count of SFAs                                   
                                if (rw.Equals("126503"))
                                {
                                    //Quarter 1
                                    if(sQuarter.Equals("1"))
                                    {
                                     sheet.Cells[7 + it, 2].Value = cellvalue;
                                    }
                                    //Quarter 2
                                    if(sQuarter.Equals("2"))
                                    {
                                        sheet.Cells[7 + it, 6].Value = cellvalue;
                                    }
                                    //Quarter 3
                                    if(sQuarter.Equals("3"))
                                    {
                                        sheet.Cells[7 + it, 10].Value = cellvalue;
                                    }
                                    //Quarter 4 
                                    //it also shows Count of SFAs for the selected Year
                                    if(sQuarter.Equals("4"))
                                    {
                                        sheet.Cells[7 + it, 14].Value = cellvalue;
                                        sheet.Cells[7 + it, 18].Value = cellvalue;
                                    }

                                    
                               }

                                //we use 126003 for total quarterly value of Count of "Y"                                
                                if (rw.Equals("126003"))
                                {
                                    //Quarter 1
                                    if (sQuarter.Equals("1"))
                                    {
                                        sheet.Cells[7 + it, 3].Value = cellvalue;
                                    }
                                    //Quarter 2
                                    if (sQuarter.Equals("2"))
                                    {
                                        sheet.Cells[7 + it, 7].Value = cellvalue;
                                    }
                                    //Quarter 3
                                    if (sQuarter.Equals("3"))
                                    {
                                        sheet.Cells[7 + it, 11].Value = cellvalue;
                                    }
                                    //Quarter 4
                                    //it also shows Count of "Y" for the selected Year
                                    if (sQuarter.Equals("4"))
                                    {
                                        sheet.Cells[7 + it, 15].Value = cellvalue;
                                        sheet.Cells[7 + it, 19].Value = cellvalue;
                                    }
                                   
                                }

                                //we use 126006 for total quarterly value of Count of "N"                                 
                                if (rw.Equals("126006"))
                                {
                                    //Quarter 1
                                    if (sQuarter.Equals("1"))
                                    {
                                        sheet.Cells[7 + it, 4].Value = cellvalue;
                                    }
                                    //Quarter 2
                                    if (sQuarter.Equals("2"))
                                    {
                                        sheet.Cells[7 + it, 8].Value = cellvalue;
                                    }
                                    //Quarter 3
                                    if (sQuarter.Equals("3"))
                                    {
                                        sheet.Cells[7 + it, 12].Value = cellvalue;
                                    }
                                    //Quarter 4
                                    //it also shows Count of "N" for the selected Year
                                    if (sQuarter.Equals("4"))
                                    {
                                        sheet.Cells[7 + it, 16].Value = cellvalue;
                                        sheet.Cells[7 + it, 20].Value = cellvalue;
                                    }
                                   
                                }

                                //we use 126009 for total quarterly value of Count of "O"                                 
                                if (rw.Equals("126009"))
                                {
                                    //Quarter 1
                                    if (sQuarter.Equals("1"))
                                    {
                                        sheet.Cells[7 + it, 5].Value = cellvalue;
                                    }
                                    //Quarter 2
                                    if (sQuarter.Equals("2"))
                                    {
                                        sheet.Cells[7 + it, 9].Value = cellvalue;
                                    }
                                    //Quarter 3
                                    if (sQuarter.Equals("3"))
                                    {
                                        sheet.Cells[7 + it, 13].Value = cellvalue;
                                    }
                                    //Quarter 4
                                    //it also shows Count of "O" for the selected Year
                                    if (sQuarter.Equals("4"))
                                    {
                                        sheet.Cells[7 + it, 17].Value = cellvalue;
                                        sheet.Cells[7 + it, 20].Value = cellvalue;
                                    }
                                    
                                }
                            }
                            
                            
                        }
                        
                        it = it + 1;		//next state                        
                       
                    }
                    if (Convert.ToInt32(location) > 0)
                        location = (string)table1.Rows[0].ItemArray.GetValue(2).ToString();	//get regionid
                }//end of state loop


                //Region or US total data
                dsre = GetReData(location, beginCyMonth, endCymonth, isQuarter);	
                DataTable table3 = dsre.Tables[0];
                DataView dv3 = table3.DefaultView;

                //Region Total
                if (!location.Equals("0"))	
                {
                    it = it + 1;   
                }
                foreach (DataRowView row in dv3)	//loop starts here
                {
                    string rw = row[0].ToString(); //get elementID
                    int cellvalue = Convert.ToInt32(row[1]); //cellvalue                    
                    //Quarterly Report 
                    if (isQuarter)
                    {
                        //126501 for Count of SFAs of first month 
                        if (rw.Equals("126501"))
                        {
                            sheet.Cells[7 + it, 2].Value = cellvalue;                           
                        }
                        //126001 for Count of "Y" of first month 
                        if (rw.Equals("126001"))
                        {
                            sheet.Cells[7 + it, 3].Value = cellvalue;                            
                        }
                        //126004 for Count of "N" of first month 
                        if (rw.Equals("126004"))
                        {
                            sheet.Cells[7 + it, 4].Value = cellvalue;                           
                        }
                        //126007 for Count of "O" of first month 
                        if (rw.Equals("126007"))
                        {
                            sheet.Cells[7 + it, 5].Value = cellvalue;                            
                        }

                        //126501 for Count of SFAs of second month 
                        if (rw.Equals("126502"))
                        {
                            sheet.Cells[7 + it, 6].Value = cellvalue;                            
                        }
                        //126002 for Count of "Y" of second month 
                        if (rw.Equals("126002"))
                        {
                            sheet.Cells[7 + it, 7].Value = cellvalue;
                            
                        }
                        //126005 for Count of "N" of second month 
                        if (rw.Equals("126005"))
                        {
                            sheet.Cells[7 + it, 8].Value = cellvalue;
                            
                        }
                        //126008 for Count of "O" of second month 
                        if (rw.Equals("126008"))
                        {
                            sheet.Cells[7 + it, 9].Value = cellvalue;
                            
                        }

                        //126503 for Count of SFAs of third month 
                        //it also shows Count of SFAs of selected quarter
                        if (rw.Equals("126503"))
                        {
                            sheet.Cells[7 + it, 10].Value = cellvalue;
                            sheet.Cells[7 + it, 14].Value = cellvalue;
                            
                            
                        }
                        //126001 for Count of "Y" of third month 
                        //it also shows Count of "Y" of selected quarter
                        if (rw.Equals("126003"))
                        {
                            sheet.Cells[7 + it, 11].Value = cellvalue;                            
                            sheet.Cells[7 + it, 15].Value = cellvalue;
                            
                        }
                        //126001 for Count of "N" of third month 
                        //it also shows Count of "N" of selected quarter
                        if (rw.Equals("126006"))
                        {
                            sheet.Cells[7 + it, 12].Value = cellvalue;                            
                            sheet.Cells[7 + it, 16].Value = cellvalue;
                           
                        }
                        //126001 for Count of "O" of third month 
                        //it also shows Count of "O" of selected quarter
                        if (rw.Equals("126009"))
                        {
                            sheet.Cells[7 + it, 13].Value = cellvalue;                            
                            sheet.Cells[7 + it, 17].Value = cellvalue;
                            
                        }
                    }
                    else
                    {
                        //get the value for Quarter
                        string sQuarter = row[2].ToString();
                        //we use 126503 for total quarterly value of Count of SFAs                         
                        if (rw.Equals("126503"))
                        {
                            //Quarter 1
                            if (sQuarter.Equals("1"))
                            {
                                sheet.Cells[7 + it, 2].Value = cellvalue;

                            }
                            //Quarter 2
                            if (sQuarter.Equals("2"))
                            {
                                sheet.Cells[7 + it, 6].Value = cellvalue;
                            }
                            //Quarter 3
                            if (sQuarter.Equals("3"))
                            {
                                sheet.Cells[7 + it, 10].Value = cellvalue;
                            }
                            //Quarter 4
                            //it also shows Count of SFAs of selected quarter
                            if (sQuarter.Equals("4"))
                            {
                                sheet.Cells[7 + it, 14].Value = cellvalue;
                                sheet.Cells[7 + it, 18].Value = cellvalue;
                            }
                            
                        }

                        //we use 126003 for total quarterly value of Count of "Y" 
                        
                        if (rw.Equals("126003"))
                        {
                            //Quarter 1
                            if (sQuarter.Equals("1"))
                            {
                                sheet.Cells[7 + it, 3].Value = cellvalue;
                            }
                            //Quarter 2
                            if (sQuarter.Equals("2"))
                            {
                                sheet.Cells[7 + it, 7].Value = cellvalue;
                            }
                            //Quarter 3
                            if (sQuarter.Equals("3"))
                            {
                                sheet.Cells[7 + it, 11].Value = cellvalue;
                            }
                            //Quarter 4
                            //it also shows  Count of "Y" of selected quarter
                            if (sQuarter.Equals("4"))
                            {
                                sheet.Cells[7 + it, 15].Value = cellvalue;
                                sheet.Cells[7 + it, 19].Value = cellvalue;
                            }                            
                        }

                        //we use 126006 for total quarterly value of Count of "N"                       
                        if (rw.Equals("126006"))
                        {
                            //Quarter 1
                            if (sQuarter.Equals("1"))
                            {
                                sheet.Cells[7 + it, 4].Value = cellvalue;
                            }
                            //Quarter 2
                            if (sQuarter.Equals("2"))
                            {
                                sheet.Cells[7 + it, 8].Value = cellvalue;
                            }
                            //Quarter 3
                            if (sQuarter.Equals("3"))
                            {
                                sheet.Cells[7 + it, 12].Value = cellvalue;
                            }
                            //Quarter 4
                            //it also shows Count of "N" of selected quarter  
                            if (sQuarter.Equals("4"))
                            {
                                sheet.Cells[7 + it, 16].Value = cellvalue;
                                sheet.Cells[7 + it, 20].Value = cellvalue;
                            }
                            
                        }

                        //we use 126009 for total quarterly value of Count of "O"                        
                        if (rw.Equals("126009"))
                        {
                            //Quarter 1
                            if (sQuarter.Equals("1"))
                            {
                                sheet.Cells[7 + it, 5].Value = cellvalue;
                            }
                            //Quarter 2
                            if (sQuarter.Equals("2"))
                            {
                                sheet.Cells[7 + it, 9].Value = cellvalue;
                            }
                            //Quarter 3
                            if (sQuarter.Equals("3"))
                            {
                                sheet.Cells[7 + it, 13].Value = cellvalue;
                            }
                            //Quarter 4
                            //it also shows Count of "O" of selected quarter  
                            if (sQuarter.Equals("4"))
                            {
                                sheet.Cells[7 + it, 17].Value = cellvalue;
                                sheet.Cells[7 + it, 21].Value = cellvalue;
                            }
                            
                        }
                    }
                   
                }
               
                if (location.Equals("0"))	//US total
                {
                    sheet.Cells[7, 1].Value = "NATIONAL TOTAL";
                    sheet.Cells[7, 1].Format.Font.Bold = 2;
                }
                else
                {
                    sheet.Cells[7 + it, 1].Value = "REGIONAL TOTAL";
                    sheet.Cells[7+it, 1].Format.Font.Bold = 2;
                }
                it = 0;
            }//end of no data

        }//end of void

        //show data on pages

        private SAWorksheet createOneSheet()
        {
            if (sheetNumber > 0)
                xlApp.Worksheets[sheetNumber].Copy();

            sheetNumber++;

            SAWorksheet sheet = xlApp.Worksheets[sheetNumber];
            
            //clearn page content            
            for (int i = 7; i < 60; i++)
            {
                for (int j = 1; j < 22; j++)
                {
                    sheet.Cells[i, j].Value = null;
                    sheet.Cells[i, j].Format.Font.Bold = 0;
                }
            }            
            return sheet;
        }

        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            year = timeIn[0].Substring(0, 4);

            //chose Quarter
            if (this.TimeList.Length == 6)
            {
                isQuarter = true;
                quarter = Convert.ToInt32(this.TimeList.Substring(5, 1));
                //get beginCYmonth and endCYmonth for Quarter 1
                if (quarter == 1)
                {
                    beginCyMonth = (Convert.ToInt32(year) - 1) * 100 + 10;
                    endCyMonth = (Convert.ToInt32(year) - 1) * 100 + 12;
                }
                //get beginCYmonth and endCYmonth for Quarter 2
                else if (quarter==2)
                {
                    beginCyMonth = (Convert.ToInt32(year) * 100 + 1);
                    endCyMonth = (Convert.ToInt32(year) * 100 + 3);
                }
                //get beginCYmonth and endCYmonth for Quarter 3
                else if (quarter == 3)
                {
                    beginCyMonth = (Convert.ToInt32(year) * 100 + 4);
                    endCyMonth=(Convert.ToInt32(year) * 100 + 6);
                }
                //get beginCYmonth and endCYmonth for Quarter 4
                else if (quarter == 4)
                {
                    beginCyMonth = (Convert.ToInt32(year) * 100 + 7);
                    endCyMonth = (Convert.ToInt32(year) * 100 + 9);
                }
                
            }
            // choose year
            else if (this.TimeList.Length == 4)
            {
                isQuarter = false;
                quarter = 0;
                //get beginCYmonth and endCYmonth for selected year
                beginCyMonth = (Convert.ToInt32(year) - 1) * 100 + 10;
                endCyMonth = Convert.ToInt32(year)*100 + 9;

            }
                                    
        }

        protected override void GetLocationList()
        {
           
        }
    }
}