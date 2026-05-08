/*
 * SNAF013-R4P
 * CR1895: Create a duplicate report titled WIC Fed/State/Local NSA Outlays (SNFA013-R4) - Public Use - 
 * that will pull the data from Public Use database so that this report will match keydata numbers
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNFA013R4P.cs 2     6/06/13 3:11p Jshi $
 * WIC FED/STATE/LOCAL NSA OUTLAYS 
 * 
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

using System.Collections;

namespace Ndb8.Business
{

    public class NdbSNFA013R4P : NdbReport
    {
        protected int cy;	//store selected year
        protected int cyMonth;	//store selected year month
        protected string locationId;	//the selected location
        protected int sheetNumber;
        protected int i;	//the index for output row
        protected int regionid;	//region id or the selected state related region id 
        string con = NdbConfiguration.ConnectionString;
        string reportDate, reportTime;
        protected bool bo = false;	//for select US total
        protected bool la = false;	//for region -2
        protected bool lb = false;	//for region -4

        protected string lagencyId;	//store previou agencyid
        private string[] regionName = { "NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN" };

        public NdbSNFA013R4P()
        {
            sheetNumber = 0;

        }

        public override SAExcelApplication GenerateWorkBook()
        {

            xlApp = new SAExcelApplication();

            locationId = LocationIn.Replace(",", "");
            long type = Convert.ToInt64(locationId);

            if (type == 0)	//for US total
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA013R4PU.xls", false);
                bo = true;
            }
            else
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA013R4P.xls", false);
            reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");	
            PutData(xlApp, locationId, cyMonth);
            return xlApp;
        }


        private void PutData(SAExcelApplication xl, string locationId, int cyMonth)
        {
            DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(locationId, cyMonth));	//get each agency data
            DataTable table1 = ds.Tables[0];
            DataSet dsr;	//region total data
            DataTable table2;
            DataSet dsu;	//national total data
            DataTable table3;
            SAWorksheet sheet;           
            string aa = "48113"; //the element corresponding to 798A 5a01
            string bb = "48114"; //the element corresponding to 798A 5a02
            string cc = "48115"; //the element corresponding to 798A 5a03
            string dd = "48116"; //the element corresponding to 798A 5a04
            string ee = "48117"; //the element corresponding to 798A 5a05
            string ff = "48118"; //the element corresponding to 798A 5a06
            string gg = "48119"; //the element corresponding to 798A 5a07
            string hh = "48120"; //the element corresponding to 798A 5a08         
            string aa1 = "48122";//the element corresponding to 798A 5b01
            string bb1 = "48123";//the element corresponding to 798A 5b02
            string cc1 = "48124";//the element corresponding to 798A 5b03
            string dd1 = "48125";//the element corresponding to 798A 5b04
            string ee1 = "48126";//the element corresponding to 798A 5b05
            string ff1 = "48127";//the element corresponding to 798A 5b06
            string gg1 = "48128";//the element corresponding to 798A 5b07
            string hh1 = "48129";//the element corresponding to 798A 5b08
            double[] A = new double[120];	//store 798A 5a01 for elementID 48113
            double[] B = new double[120];	//store 798A 5a02 for elementID 48114
            double[] C = new double[120];	//store 798A 5a03 for elementID 48115
            double[] D = new double[120];	//store 798A 5a04 for elementID 48116
            double[] E = new double[120];	//store 798A 5a05 for elementID 48117
            double[] F = new double[120];	//store 798A 5a06 for elementID 48118
            double[] G = new double[120];	//store 798A 5a07 for elementID 48119
            double[] H = new double[120];	//store 798A 5a08 for elementID 48120            
            double[] A1 = new double[120];	//store 798A 5b01 for elementID 48122
            double[] B1 = new double[120];	//store 798A 5b02 for elementID 48123
            double[] C1 = new double[120];	//store 798A 5b03 for elementID 48124
            double[] D1 = new double[120];	//store 798A 5b04 for elementID 48125
            double[] E1 = new double[120];	//store 798A 5b05 for elementID 48126
            double[] F1 = new double[120];	//store 798A 5b06 for elementID 48127
            double[] G1 = new double[120];	//store 798A 5b07 for elementID 48128
            double[] H1 = new double[120];	//store 798A 5b08 for elementID 48129
            
            
            string agencyId;

            sheet = createOneSheet();

            int nRowCount = table1.Rows.Count;
            if (nRowCount == 0)
            {
                sheet.Cells[8, 1].Value = "No data found for the selected criteria";

                return;
            }


            /*
             ************************************************************************************
             *                          Sheet 1
             ***********************************************************************************                          
            */ 

            //get RegionID
            int lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(3));	//first regionid
                     
            for (int index = 0; index < nRowCount; index++)
            {
                //get RegionID and AgencyID
                regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(3));
                agencyId = (string)table1.Rows[index].ItemArray.GetValue(2);


                /*
                    * ***************************************************************************************************
                    * Get the Region data for elementlist including elementIDs 48113, 48114, 48115, 48117, 48118,48119
                    * ***************************************************************************************************
                    */

                // if the current Agencyid is not same to previous agencyid or it is the last record
  
                if ((!lagencyId.Equals(agencyId)) || (index == (nRowCount - 1)))	//Regional total
                {
                   //assign the current agencyid to lagencyid
                    // increase count number
                    lagencyId = agencyId;
                    i++;

                    for (int j = 2; j < 11; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
                    // if the current region is not same to previous agencyid or it is the last record
                    if ((lregionid != regionid) || (index == (nRowCount - 1)))
                    {
                        //show the region name in the first column 
                        sheet.Cells[7 + i, 1].Value = regionName[8 + Convert.ToInt32(table1.Rows[index - 1].ItemArray.GetValue(3))];

                        //get the values for the region 
                        dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(), cyMonth));
                        lregionid = regionid;
                        table2 = dsr.Tables[0];

                        int nRowCount2 = table2.Rows.Count;
                        for (int index2 = 0; index2 < nRowCount2; index2++)
                        {
                            //The column name in the sheet is "Program MGMT for State".
                            //aa: The name of the form 798A 5a Column 01 is  "State Level Expenditures General Admin" (elementID:48113).
                            //get the cellValue for elementID: 48113
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(aa))                                
                            {
                                sheet.Cells[7 + i, 2].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                A[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                            }

                            //The column name in the sheet is "Program MGMT for Local". 
                            //ee: The name of the form 798A 5a Column 05 is "Local Level Expenditures General Admin" (elementID:48117).
                            //get the cellValue for elementID: 48117
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ee))
                            {
                                sheet.Cells[7 + i, 3].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                E[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                            }

                            // The column name in the sheet is "Client Services for State".
                            //bb: The name of the form 798A 5a Column 02 is "State Level Expenditures Client Services" (elementID: 48114).
                            //get the cellValue for elementID: 48114
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(bb))
                            {
                                sheet.Cells[7 + i, 5].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                B[i] = (Convert.ToDouble(sheet.Cells[7 + i, 5].Value));
                            }

                            //The column name in the sheet is "Client Services for Local". 
                            //ff: The name of the form 798A 5a Column 06 is " Local Level Expenditures Client Services" (elementID: 48118).
                            //get the cellValue for elementID: 48118
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ff))                                
                            {
                                sheet.Cells[7 + i, 6].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                F[i] = (Convert.ToDouble(sheet.Cells[7 + i, 6].Value));
                            }

                            //The column name in the sheet is "Nutrition Education for State".
                            //cc: The name of the form 798A 5a Column 03 is "State Level Expenditures Nutrition Education" (elementID: 48115). 
                            //get the cellValue for elementID: 48115
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(cc))
                            {
                                sheet.Cells[7 + i, 8].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                C[i] = (Convert.ToDouble(sheet.Cells[7 + i, 8].Value));
                            }

                            //The column name in the sheet is "Nutrition Education for Local". 
                            //gg: The name in the form 798A 5a Column 07 is " Local Level Expenditures Nutrition Education" (elementID: 48119).
                            //get the cellValue for elementID: 48119
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(gg))
                                
                            {
                                sheet.Cells[7 + i, 9].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                G[i] = (Convert.ToDouble(sheet.Cells[7 + i, 9].Value));
                            }

                            //Sheet1 Column 4  "Program MGMT Total" is the sum of the value of elementID 48113 and the value of elementID 48117
                            if (!(A[i].Equals(0.0) && E[i].Equals(0.0)))	//sum for total
                                sheet.Cells[7 + i, 4].Value = A[i] + E[i];

                            //Sheet1 Column 7  "Client Services Total" is the sum of the value of elementID 48114 and the value of elementID 48118
                            if (!(B[i].Equals(0.0) && F[i].Equals(0.0)))
                                sheet.Cells[7 + i, 7].Value = B[i] + F[i];

                            //Sheet1 Column 10  "Nutrition Education Total" is the sum of the value of elementID 48115 and the value of elementID 48119
                            if (!(C[i].Equals(0.0) && G[i].Equals(0.0)))
                                sheet.Cells[7 + i, 10].Value = C[i] + G[i];
                        }

                        Outlay();

                    }

                    if (index != (nRowCount - 1))	//agency name
                    {
                        int ll = ((string)table1.Rows[index].ItemArray.GetValue(5)).Length;
                        if (ll > 21)
                            sheet.Cells[7 + i, 1].Value = ((string)table1.Rows[index].ItemArray.GetValue(5)).Substring(0, 21);
                        else
                            sheet.Cells[7 + i, 1].Value = (string)table1.Rows[index].ItemArray.GetValue(5);
                    }

                }

                /*
                 * ********************************************************************************************************
                 * get individual Agency data for elementlist including elementIDs 48113, 48114, 48115, 48117, 48118,48119
                 * ********************************************************************************************************
                 */

                //The column name in the sheet is "Program MGMT for State".
                //aa: The name of the form 798A 5a Column 01 is "State Level Expenditures General Admin"  (elementID:48113). 
                //get the cellValue for elementID: 48113
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(aa))
                {
                    sheet.Cells[7 + i, 2].Value = table1.Rows[index].ItemArray.GetValue(1);
                    A[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Program MGMT for Local".
                //ee: The name of the form 798A 5a Column 05 is "Local Level Expenditures General Admin" (elementID:48117). 
                //get the cellValue for elementID: 48117
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(ee))
                {
                    sheet.Cells[7 + i, 3].Value = table1.Rows[index].ItemArray.GetValue(1);
                    E[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //The column name in the sheet is "Client Services for State".
                //bb: The name of the form 798A 5a Column 02 is "State Level Expenditures Client Services" (elementID: 48114). 
                //get the cellValue for elementID: 48114
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(bb))                    
                {
                    sheet.Cells[7 + i, 5].Value = table1.Rows[index].ItemArray.GetValue(1);
                    B[i] = (Convert.ToDouble(sheet.Cells[7 + i, 5].Value));
                }

                //The column name in the sheet is "Client Services for Local".
                //ff: The name of the form 798A 5a Column 06 is "Local Level Expenditures Client Services" (elementID: 48118). 
                //get the cellValue for elementID: 48118
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(ff))                    
                {
                    sheet.Cells[7 + i, 6].Value = table1.Rows[index].ItemArray.GetValue(1);
                    F[i] = (Convert.ToDouble(sheet.Cells[7 + i, 6].Value));
                }

                // The column name in the sheet is "Nutrition Education for State".
                //cc: The name of the form 798A 5a Column 03 is "State Level Expenditures Nutrition Education" (elementID: 48115). 
                //get the cellValue for elementID: 48115
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(cc))                    
                {
                    sheet.Cells[7 + i, 8].Value = table1.Rows[index].ItemArray.GetValue(1);
                    C[i] = (Convert.ToDouble(sheet.Cells[7 + i, 8].Value));
                }

                //The column name in the sheet is "Nutrition Education for Local".
                //gg: The name of the form 798A 5a Column 07 is  "Local Level Expenditures Nutrition Education" (elementID: 48119).
                //get the cellValue for elementID: 48119
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(gg))                    
                {
                    sheet.Cells[7 + i, 9].Value = table1.Rows[index].ItemArray.GetValue(1);
                    G[i] = (Convert.ToDouble(sheet.Cells[7 + i, 9].Value));
                }

                //Sheet1 Column 4  "Program MGMT Total" is the sum of the value of elementID 48113 and the value of elementID 48117
                if (!(A[i].Equals(0.0) && E[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = A[i] + E[i];

                //Sheet1 Column 7  "Client Services Total" is the sum of the value of elementID 48114 and the value of elementID 48118
                if (!(B[i].Equals(0.0) && F[i].Equals(0.0)))
                    sheet.Cells[7 + i, 7].Value = B[i] + F[i];

                //Sheet1 Column 10  "Nutrition Education Total" is the sum of the value of elementID 48115 and the value of elementID 48119
                if (!(C[i].Equals(0.0) && G[i].Equals(0.0)))
                    sheet.Cells[7 + i, 10].Value = C[i] + G[i];
            }

            //get the values for National total including elementIDs 48113, 48114, 48115, 48117, 48118,48119
            dsu = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData("0", cyMonth));
            table3 = dsu.Tables[0];
            int nRowCount3 = table3.Rows.Count;
            sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 11; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
            if (!bo)
                for (int j = 7; j < (8 + i); j++)	// draw border
                    for (int k = 1; k < 11; k++)
                    {                        
                        sheet.Cells[j, k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
                        sheet.Cells[j, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
                    }


            /*
                * ********************************************************************************************************
                * get National Total Data for elementlist including elementIDs 48113, 48114, 48115, 48117, 48118,48119
                * ********************************************************************************************************
                */
            for (int index2 = 0; index2 < nRowCount3; index2++)
            {
                //The column name in the sheet is "Program MGMT for State".
                //aa: The name of form 798A 5a Column 01 is "State Level Expenditures General Admin" (elementID:48113).
                //get the cellValue for elementID: 48113
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(aa))
                    
                {
                    sheet.Cells[7 + i, 2].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    A[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Program MGMT for Local".
                //ee: The name of form 798A 5a Column 05 is "Local Level Expenditures General Admin" (elementID:48117). 
                //get the cellValue for elementID: 48117

                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ee))                    
                {
                    sheet.Cells[7 + i, 3].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    E[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //The column name in the sheet is "Client Services for State".
                //bb: The name of form 798A 5a Column 02 is "State Level Expenditures Client Services" (elementID: 48114). 
                //get the cellValue for elementID: 48114
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(bb))                   
                {

                    sheet.Cells[7 + i, 5].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    B[i] = (Convert.ToDouble(sheet.Cells[7 + i, 5].Value));
                }

                //The column name in the sheet is "Client Services for Local".
                //ff: The name of form 798A 5a Column 06  is "Local Level Expenditures Client Services" (elementID: 48118). 
                //get the cellValue for elementID: 48118
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ff))                    
                {
                    sheet.Cells[7 + i, 6].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    F[i] = (Convert.ToDouble(sheet.Cells[7 + i, 6].Value));
                }

                //The column name in the sheet is "Nutrition Education for State".
                //cc: The name of form 798A 5a Column 03 "State Level Expenditures Nutrition Education" (elementID: 48115). 
                //get the cellValue for elementID: 48115
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(cc))                    
                {

                    sheet.Cells[7 + i, 8].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    C[i] = (Convert.ToDouble(sheet.Cells[7 + i, 8].Value));
                }

                //The column name in the sheet is "Nutrition Education for Local".
                //gg: The name of form 798A 5a Column 07 is "Local Level Expenditures Nutrition Education" (elementID: 48119). 
                //get the cellValue for elementID: 48119
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(gg))                    
                {
                    sheet.Cells[7 + i, 9].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    G[i] = (Convert.ToDouble(sheet.Cells[7 + i, 9].Value));
                }

                //Sheet1 Column 4  "Program MGMT Total" is the sum of the value of elementID 48113 and the value of elementID 48117
                if (!(A[i].Equals(0.0) && E[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = A[i] + E[i];

                //Sheet1 Column 7  "Client Services Total" is the sum of the value of elementID 48114 and the value of elementID 48118
                if (!(B[i].Equals(0.0) && F[i].Equals(0.0)))
                    sheet.Cells[7 + i, 7].Value = B[i] + F[i];

                //Sheet1 Column 10  "Nutrition Education Total" is the sum of the value of elementID 48115 and the value of elementID 48119
                if (!(C[i].Equals(0.0) && G[i].Equals(0.0)))
                    sheet.Cells[7 + i, 10].Value = C[i] + G[i];
            }



            /*
             ****************************************************************************************************
             *                          Sheet 2
             ****************************************************************************************************                          
            */

            //get RegionID
            lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(3));
            sheet = createOneSheet();


            for (int index = 0; index < nRowCount; index++)
            {
                //get RegionID and AgencyID
                regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(3));
                agencyId = (string)table1.Rows[index].ItemArray.GetValue(2);

                /*
                  * ***************************************************************************************************
                  * Get the Region data for elementlist including elementIDs 48116, 48120
                  * ***************************************************************************************************
                  */

                // if the current Agencyid is not same to previous agencyid or it is the last record
  
                if (!lagencyId.Equals(agencyId) || (index == (nRowCount - 1)))
                {
                    lagencyId = agencyId;
                    i++;

                    for (int j = 2; j <8; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
                    // if the current region is not same to previous agencyid or it is the last record
                    if ((lregionid != regionid) || (index == (nRowCount - 1)))
                    {
                        sheet.Cells[7 + i, 1].Value = regionName[8 + Convert.ToInt32(table1.Rows[index - 1].ItemArray.GetValue(3))];
                        dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(), cyMonth));
                        lregionid = regionid;
                        table2 = dsr.Tables[0];
                        int nRowCount2 = table2.Rows.Count;

                        for (int index2 = 0; index2 < nRowCount2; index2++)
                        {

                            //The column name in the sheet is "Breastfeeding for State".
                            //dd: The name of form 798a 5a Column 04 is "State Level Expenditures Breastfeeding" (elementID: 48116). 
                            //get the cellvalue of elementID: 48116
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(dd))                                
                            {
                                sheet.Cells[7 + i, 2].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                D[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                            }

                            //The column name in the sheet is "Breastfeeding for Local".
                            //hh: The name of form 798a 5a Column 08  is "Local Level Expenditures Breadstfeeding" (elementID: 48120) . 
                            //get the cellvalue of elementID: 48120
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(hh))                                
                            {
                                sheet.Cells[7 + i, 3].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                H[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                            }

                            //Sheet 2 Column 4 "BreastFeeding Total" is the sum of the value of elementID 48116 and the vlaue of element 48120
                            if (!(D[i].Equals(0.0) && H[i].Equals(0.0)))
                                sheet.Cells[7 + i, 4].Value = D[i] + H[i];

                            //Sheet 2 Column 5 "Total  State" is the sum of the value of elementIDs 48113,48114, 48115 and 48116
                            if (!(A[i].Equals(0.0) && B[i].Equals(0.0) && C[i].Equals(0.0) && D[i].Equals(0.0)))
                                sheet.Cells[7 + i, 5].Value = A[i] + B[i] + C[i] + D[i];

                            //Sheet 2 Column 6 "Total  Local" is the sum of the value of elementIDs 48117,48118, 48119 and 48120
                            if (!(E[i].Equals(0.0) && F[i].Equals(0.0) && G[i].Equals(0.0) && H[i].Equals(0.0)))
                                sheet.Cells[7 + i, 6].Value = E[i] + F[i] + G[i] + H[i];

                            //Sheet 2 Column 7 "Total  Total" is the sum of the value of elementIDs 48113,48114, 48115,48116, 48117,48118, 48119 and 48120
                            if (!(A[i].Equals(0.0) && B[i].Equals(0.0) && C[i].Equals(0.0) && D[i].Equals(0.0) && 
                                E[i].Equals(0.0) && F[i].Equals(0.0) && G[i].Equals(0.0) && H[i].Equals(0.0)))
                            {
                                sheet.Cells[7 + i, 7].Value = A[i] + B[i] + C[i] + D[i] + E[i] + F[i] + G[i] + H[i]; 
                            }
                        }

                        Outlay();
                    }

                    if (index != (nRowCount - 1))
                    {
                        int ll = ((string)table1.Rows[index].ItemArray.GetValue(5)).Length;
                        if (ll > 21)
                            sheet.Cells[7 + i, 1].Value = ((string)table1.Rows[index].ItemArray.GetValue(5)).Substring(0, 21);
                        else
                            sheet.Cells[7 + i, 1].Value = (string)table1.Rows[index].ItemArray.GetValue(5);
                    }

                }
                if (index == (nRowCount - 1))	//for last agency
                {
                    i--;
                    i--;
                    i--;
                }

                /*
               * ********************************************************************************************************
               * get individual Agency data for elementlist including elementIDs 48116 and 48120
               * ********************************************************************************************************
               */

                // The column name in the sheet is "Breadstfeeding for State".
                 //dd: The name of form 798a 5a Column 04 is "State Level Expenditures for Breastfeeding" (elementID: 48116).
                 //get the cellvalue of elementID: 48116
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(dd))
                {
                    sheet.Cells[7 + i, 2].Value = table1.Rows[index].ItemArray.GetValue(1);
                    D[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Breadstfeeding for Local".
                //hh: The name of form 798a 5a Column 08 is  "Local Level Expenditures for Breastfeeding" (elementID: 48120). 
                //get the cellvalue of elementID: 48120
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(hh))
                {
                    sheet.Cells[7 + i, 3].Value = table1.Rows[index].ItemArray.GetValue(1);
                    H[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //
                //Sheet 2 Column 4 "BreastFeeding Total" is the sum of the value of elementID 48116 and the vlaue of element 48120
                if (!(D[i].Equals(0.0) && H[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = D[i] + H[i];

                //Sheet 2 Column 5 "Total  State" is the sum of the value of elementIDs 48113,48114, 48115 and 48116
                if (!(A[i].Equals(0.0) && B[i].Equals(0.0) && C[i].Equals(0.0) && D[i].Equals(0.0)))
                    sheet.Cells[7 + i, 5].Value = A[i] + B[i] + C[i] + D[i];

                //Sheet 2 Column 6 "Total  Local" is the sum of the value of elementIDs 48117,48118, 48119 and 48120
                if (!(E[i].Equals(0.0) && F[i].Equals(0.0) && G[i].Equals(0.0) && H[i].Equals(0.0)))
                    sheet.Cells[7 + i, 6].Value = E[i] + F[i] + G[i] + H[i];

                //Sheet 2 Column 7 "Total  Total" is the sum of the value of elementIDs 48113,48114, 48115,48116, 48117,48118, 48119 and 48120
                if (!(A[i].Equals(0.0) && B[i].Equals(0.0) && C[i].Equals(0.0) && D[i].Equals(0.0) && 
                    E[i].Equals(0.0) && F[i].Equals(0.0) && G[i].Equals(0.0) && H[i].Equals(0.0)))
                {
                    sheet.Cells[7 + i, 7].Value = A[i] + B[i] + C[i] + D[i] + E[i] + F[i] + G[i] + H[i];
                }
            }

            i++;
            i++;
            i++;
            sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            
            for (int j = 2; j <8; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
            if (!bo)
                for (int j = 7; j < (8 + i); j++)	// draw border
                    for (int k = 1; k < 8; k++)
                    {
                        sheet.Cells[j, k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
                        sheet.Cells[j, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
                    }


            /*
              * ********************************************************************************************************
              * get National Total Data for elementlist including elementIDs 48116 and 48120
              * ********************************************************************************************************
              */
            for (int index2 = 0; index2 < nRowCount3; index2++)
            {

                //The column name in the sheet is "Breadstfeeding for State".
                //dd: The name of form 798a 5a Column 04 is "State Level Expenditures for Breastfeeding" (elementID: 48116). 
                //get the cellValue of elementID 48116
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(dd))                    
                {
                    sheet.Cells[7 + i, 2].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    D[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Breadstfeeding for Local".
                //hh: The name of form 798a 5a column 08 is "Local Level Expenditures for Breastfeeding" (elementID: 48120). 
                //get the cellValue of elementID 48120
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(hh))                    
                {
                    sheet.Cells[7 + i, 3].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    H[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //Sheet 2 Column 4 "BreastFeeding Total" is the sum of the value of elementID 48116 and the vlaue of element 48120
                if (!(D[i].Equals(0.0) && H[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = D[i] + H[i];

                //Sheet 2 Column 5 "Total  State" is the sum of the value of elementIDs 48113,48114, 48115 and 48116
                if (!(A[i].Equals(0.0) && B[i].Equals(0.0) && C[i].Equals(0.0) && D[i].Equals(0.0)))
                    sheet.Cells[7 + i, 5].Value = A[i] + B[i] + C[i] + D[i];

                //Sheet 2 Column 6 "Total  Local" is the sum of the value of elementIDs 48117,48118, 48119 and 48120
                if (!(E[i].Equals(0.0) && F[i].Equals(0.0) && G[i].Equals(0.0) && H[i].Equals(0.0)))
                    sheet.Cells[7 + i, 6].Value = E[i] + F[i] + G[i] + H[i];

                //Sheet 2 Column 7 "Total  Total" is the sum of the value of elementIDs 48113,48114, 48115,48116, 48117,48118, 48119 and 48120
                if (!(A[i].Equals(0.0) && B[i].Equals(0.0) && C[i].Equals(0.0) && D[i].Equals(0.0) && 
                    E[i].Equals(0.0) && F[i].Equals(0.0) && G[i].Equals(0.0) && H[i].Equals(0.0)))
                {
                    sheet.Cells[7 + i, 7].Value = A[i] + B[i] + C[i] + D[i] + E[i] + F[i] + G[i] + H[i];
                }
            }


            /*
           ***************************************************************************************************
            *                          Sheet 3
           ***************************************************************************************************                         
            */

            //get the RegionID
            lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(3));
            sheet = createOneSheet();

            

            // if the current Agencyid is not same to previous agencyid or it is the last record
            for (int index = 0; index < nRowCount; index++)
            {
                //get RegionID and AgencyID
                regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(3));
                agencyId = (string)table1.Rows[index].ItemArray.GetValue(2);

                if (!lagencyId.Equals(agencyId) || (index == (nRowCount - 1)))
                {
                    lagencyId = agencyId;
                    i++;

                    for (int j = 2; j < 11; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
                    /*
                     * ***************************************************************************************************
                     * Get the Region data for elementlist including elementIDs 48122, 48123,48124,48126,48127,48128
                     * ***************************************************************************************************
                    */
                    if ((lregionid != regionid) || (index == (nRowCount - 1)))
                    {
                        sheet.Cells[7 + i, 1].Value = regionName[8 + Convert.ToInt32(table1.Rows[index - 1].ItemArray.GetValue(3))];
                        dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(), cyMonth));
                        lregionid = regionid;
                        table2 = dsr.Tables[0];
                        int nRowCount2 = table2.Rows.Count;
                        for (int index2 = 0; index2 < nRowCount2; index2++)
                        {
                            //The column name in the sheet is "Program MGMT for State".
                            //aa1: The name of form 798a 5b column 01 is "State Level Expenditures General Admin"  (elementID: 48122). 
                            //get the cellvalue of elementID:48122
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(aa1))
                            {
                                sheet.Cells[7 + i, 2].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                A1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                            }

                            //The column name in the sheet is "Program MGMT for Local".
                            //ee1: The name of form 798a 5b Column 05 is "Local Level Expenditures General Admin" (elementID: 48126). 
                            //get the cellvalue of elementID: 48126
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ee1))                                
                            {
                                sheet.Cells[7 + i, 3].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                E1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                            }

                            //The column name in the sheet is "Client Services for State".
                            //bb1: The name of form 798a 5b Column 02 is "State Level Expenditures Client Services" (elementID: 48123). 
                            //get the cellValue of elementID: 48123
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(bb1))                                
                            {
                                sheet.Cells[7 + i, 5].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                B1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 5].Value));
                            }

                            //The column name in the sheet is "Client Services for Local".
                            //ff1: The name of form 798a 5b Column 06 is "Local Level Expenditures Client Services"  (elementID: 48127). 
                            //get the cellvalue of elementID: 48127
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ff1))                                
                            {
                                sheet.Cells[7 + i, 6].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                F1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 6].Value));
                            }

                            //The column name in the sheet is "Nutrition Education for State". 
                            //cc1: The name of form 798a 5b Column 03 is "State Level Expenditures Nutrition Education" (elementID: 48124). 
                            //get the cellvalue of elementID: 48124
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(cc1))                                
                            {
                                sheet.Cells[7 + i, 8].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                C1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 8].Value));
                            }

                            //The name in the the Sheet: Nutrition Education for Local.
                            //gg1: The name of form  798a 5b Column 07 is "Local Level Expenditures Nutrition Education" (elementID: 48128). 
                            //get the cellValue of elementID: 48128
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(gg1))                                
                            {
                                sheet.Cells[7 + i, 9].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                G1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 9].Value));
                            }
                            //Sheet 3 Column 4 "Program MGMT Total" is the sum of the value of elementids 48122 and 48126
                            if (!(A1[i].Equals(0.0) && E1[i].Equals(0.0)))
                                sheet.Cells[7 + i, 4].Value = A1[i] + E1[i];

                            //Sheet 3 Column 7 "Client Services Total" is the sum of the value of elementids 48123 and 48127
                            if (!(B1[i].Equals(0.0) && F1[i].Equals(0.0)))
                                sheet.Cells[7 + i, 7].Value = B1[i] + F1[i];

                            //Sheet 3 Column 10 "Client Services Total" is the sum of the value of elementids 48124 and 48128
                            if (!(C1[i].Equals(0.0) && G1[i].Equals(0.0)))
                                sheet.Cells[7 + i, 10].Value = C1[i] + G1[i];
                        }

                        Outlay();
                    }

                    if (index != (nRowCount - 1))
                    {
                        int ll = ((string)table1.Rows[index].ItemArray.GetValue(5)).Length;
                        if (ll > 21)
                            sheet.Cells[7 + i, 1].Value = ((string)table1.Rows[index].ItemArray.GetValue(5)).Substring(0, 21);
                        else
                            sheet.Cells[7 + i, 1].Value = (string)table1.Rows[index].ItemArray.GetValue(5);
                    }

                }

                /*
               * ********************************************************************************************************
               * get individual Agency data for elementlist including elementIDs 48122, 48123,48124,48126,48127,48128
               * ********************************************************************************************************
               */

                //The column name in the sheet is "Program MGMT for State".
                //aa1: The name of form 798a 5b column 01 is "State Level Expenditures for General Admin" (elementID: 48122). 
                //get the cellvalue of elementID:48122
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(aa1))                    
                {
                    sheet.Cells[7 + i, 2].Value = table1.Rows[index].ItemArray.GetValue(1);
                    A1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Program MGMT for Local".
                //ee1: The name of form 798a 5b Column 05 is "Local Level Expenditures for General Admin" (elementID: 48126).
                //get the cellvalue of elementID: 48126
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(ee1))                    
                {
                    sheet.Cells[7 + i, 3].Value = table1.Rows[index].ItemArray.GetValue(1);
                    E1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //The column name in the sheet is "Client Services for State".
                //bb1: The name of form 798a 5b Column 02 is "State Level Expenditures for Client Services" (elementID: 48123). 
                //get the cellValue of elementID: 48123
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(bb1))                    
                {
                    sheet.Cells[7 + i, 5].Value = table1.Rows[index].ItemArray.GetValue(1);
                    B1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 5].Value));
                }

                //The column name in the sheet is "Client Services for Local".
                //ff1: The name of form 798a 5b Column 06 is "Local Level Expenditures for Client Services" (elementID: 48127). 
                //get the cellvalue of elementID: 48127
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(ff1))                    
                {
                    sheet.Cells[7 + i, 6].Value = table1.Rows[index].ItemArray.GetValue(1);
                    F1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 6].Value));
                }

                //The column name in the sheet is "Nutrition Education for State".
                //cc1: The name of form 798a 5b Column 03 is "State Level Expenditures for Nutrition Education" (elementID: 48124). 
                //get the cellvalue of elementID: 48124
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(cc1))                    
                {
                    sheet.Cells[7 + i, 8].Value = table1.Rows[index].ItemArray.GetValue(1);
                    C1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 8].Value));
                }

                //The column name in the sheet is "Nutrition Education for Local".
                //gg1: The name of form 798a 5b Column 07 is "Local Level Expenditures for Nutrition Education" (elementID: 48128). 
                //get the cellValue of elementID: 48128
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(gg1))
                    
                {
                    sheet.Cells[7 + i, 9].Value = table1.Rows[index].ItemArray.GetValue(1);
                    G1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 9].Value));
                }

                //Sheet 3 Column 4 "Program MGMT Total" is the sum of the value of elementids 48122 and 48126
                if (!(A1[i].Equals(0.0) && E1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = A1[i] + E1[i];

                //Sheet 3 Column 7 "Client Services Total" is the sum of the value of elementids 48123 and 48127
                if (!(B1[i].Equals(0.0) && F1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 7].Value = B1[i] + F1[i];

                //Sheet 3 Column 10 "Client Services Total" is the sum of the value of elementids 48124 and 48128
                if (!(C1[i].Equals(0.0) && G1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 10].Value = C1[i] + G1[i];
            }

            sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 11; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
            if (!bo)
                for (int j = 7; j < (8 + i); j++)	// draw border
                    for (int k = 1; k < 11; k++)
                    {
                        sheet.Cells[j, k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
                        sheet.Cells[j, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
                    }

                 /*
                 * ***************************************************************************************************
                 * Get the National data for elementlist including elementIDs 48122, 48123,48124,48126,48127,48128
                 * ***************************************************************************************************
                 */

            for (int index2 = 0; index2 < nRowCount3; index2++)
            {

                //The column name in the sheet is "Program MGMT for State".
                //aa1: The name of form 798a 5b column 01 is "State Level Expenditures for General Admin"(elementID: 48122). 
                //get the cellvalue of elementID:48122
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(aa1))                    
                {
                    sheet.Cells[7 + i, 2].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    A1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Program MGMT for Local".
                //ee1: The name of form 798a 5b Column 05 is "Local Level Expenditures for General Admin" (elementID: 48126). 
                //get the cellvalue of elementID: 48126
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ee1))                   
                {
                    sheet.Cells[7 + i, 3].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    E1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //The column name in the sheet is "Client Services for State".
                //bb1: The name of form 798a 5b Column 02 is "State Level Expenditures for Client Services" (elementID: 48123). 
                //get the cellValue of elementID: 48123
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(bb1))                    
                {
                    sheet.Cells[7 + i, 5].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    B1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 5].Value));
                }

                // The column name in the sheet is "Client Services for Local".
                //ff1: The name of form 798a 5b Column 06 is "Local Level Expenditures for Client Services" (elementID: 48127). 
                //get the cellvalue of elementID: 48127
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(ff1))                  
                {
                    sheet.Cells[7 + i, 6].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    F1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 6].Value));
                }

                //The column name in the sheet is "Nutrition Education for State".
                //cc1: The name of form 798a 5b Column 03 is "State Level Expenditures for Nutrition Education" (elementID: 48124). 
                //get the cellvalue of elementID: 48124
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(cc1))                   
                {
                    sheet.Cells[7 + i, 8].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    C1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 8].Value));
                }

                //The column name in the sheet is "Nutrition Education for Local".
                //gg1: The name of form 798a 5b Column 07 is "Local Level Expenditures for Nutrition Education" (elementID: 48128).
                //get the cellValue of elementID: 48128
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(gg1))                  
                {
                    sheet.Cells[7 + i, 9].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    G1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 9].Value));
                }
                //Sheet 3 Column 4 "Program MGMT Total" is the sum of the value of elementids 48122 and 48126
                if (!(A1[i].Equals(0.0) && E1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = A1[i] + E1[i];

                //Sheet 3 Column 7 "Client Services Total" is the sum of the value of elementids 48123 and 48127
                if (!(B1[i].Equals(0.0) && F1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 7].Value = B1[i] + F1[i];

                //Sheet 3 Column 10 "Client Services Total" is the sum of the value of elementids 48124 and 48128
                if (!(C1[i].Equals(0.0) && G1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 10].Value = C1[i] + G1[i];
            }

            /*
            ***************************************************************************************************
             *                          Sheet 4
             ***************************************************************************************************                          
             */
            //get RegionID
            lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(3));

            sheet = createOneSheet();

            for (int index = 0; index < nRowCount; index++)
            {
                //get RegionID and AgencyID
                regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(3));
                agencyId = (string)table1.Rows[index].ItemArray.GetValue(2);

                /*
                 * ***************************************************************************************************
                 * Get the Region data for elementlist including elementIDs 48125 and 48129
                 * ***************************************************************************************************
                 */

                if (!lagencyId.Equals(agencyId) || (index == (nRowCount - 1)))
                {
                    lagencyId = agencyId;
                    i++;
                    for (int j = 2; j < 8; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
                    
                    if ((lregionid != regionid) || (index == (nRowCount - 1)))
                    {
                        sheet.Cells[7 + i, 1].Value = regionName[8 + Convert.ToInt32(table1.Rows[index - 1].ItemArray.GetValue(3))];
                        dsr = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTotalData(lregionid.ToString(), cyMonth));
                        lregionid = regionid;
                        table2 = dsr.Tables[0];
                        int nRowCount2 = table2.Rows.Count;
                        for (int index2 = 0; index2 < nRowCount2; index2++)
                        {
                            //The column name in the sheet is "Breadstfeeding for State".
                            //dd: The name of form 798a 5b Column 04 is "State Level Expenditures for Breadstfeeding" (elementID: 48125).
                            //get the cellvalue of elementID: 48125
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(dd1))                                
                            {
                                sheet.Cells[7 + i, 2].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                D1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                            }

                            //The column name in the sheet is "Breadstfeeding for Local".
                            //hh: The name of form 798a 5b column 08 is "Local Level Expenditures for Breadstfeeding" (elementID: 48129). 
                            //get the cellvalue of elementID: 48129
                            if (table2.Rows[index2].ItemArray.GetValue(0).ToString().Equals(hh1))                                
                            {
                                sheet.Cells[7 + i, 3].Value = table2.Rows[index2].ItemArray.GetValue(1);
                                H1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                            }

                            //Sheet 4 Column 4 "Breastfeeding Total" is the sum of the value of elementids 48125 and 48129
                            if (!(D1[i].Equals(0.0) && H1[i].Equals(0.0)))
                                sheet.Cells[7 + i, 4].Value = D1[i] + H1[i];

                            //Sheet 4 Column 5 "Total State" is the sum of the value of elementids 48122, 48123,48124 and 48125
                            if (!(A1[i].Equals(0.0) && B1[i].Equals(0.0) && C1[i].Equals(0.0) && D1[i].Equals(0.0)))
                                sheet.Cells[7 + i, 5].Value = A1[i] + B1[i] + C1[i] + D1[i];

                            //Sheet 4 Column 6 "Total Local" is the sum of the value of elementids 48126, 48127,48128 and 48129
                            if (!(E1[i].Equals(0.0) && F1[i].Equals(0.0) && G1[i].Equals(0.0) && H1[i].Equals(0.0)))
                                sheet.Cells[7 + i, 6].Value = E1[i] + F1[i] + G1[i] + H1[i];

                            //Sheet 4 Column 7 "Total Total" is the sum of the value of elementids 48122, 48123,48124, 48125, 48126, 48127,48128 and 48129
                            if(!(A1[i].Equals(0.0) && B1[i].Equals(0.0) && C1[i].Equals(0.0) && D1[i].Equals(0.0) && 
                                E1[i].Equals(0.0) && F1[i].Equals(0.0) && G1[i].Equals(0.0) && H1[i].Equals(0.0)))
                                sheet.Cells[7 + i, 7].Value = A1[i] + B1[i] + C1[i] + D1[i] + E1[i] + F1[i] + G1[i] + H1[i];
                        }

                        Outlay();
                    }

                    if (index != (nRowCount - 1))
                    {
                        int ll = ((string)table1.Rows[index].ItemArray.GetValue(5)).Length;
                        if (ll > 21)
                            sheet.Cells[7 + i, 1].Value = ((string)table1.Rows[index].ItemArray.GetValue(5)).Substring(0, 21);
                        else
                            sheet.Cells[7 + i, 1].Value = (string)table1.Rows[index].ItemArray.GetValue(5);
                    }

                }

                if (index == (nRowCount - 1))
                {
                    i--;
                    i--;
                    i--;
                }


                /*
                 * ***************************************************************************************************
                 * Get the Agencies data for elementlist including elementIDs 48125 and 48129
                 * ***************************************************************************************************
                 */

                //The column name in the sheet is "Breadstfeeding for State".
                //dd: The name of form 798a 5b Column 04 is "State Level Expenditures for Breadstfeeding" (elementID: 48125).
                //get the cellvalue of elementID: 48125
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(dd1))                    
                {
                    sheet.Cells[7 + i, 2].Value = table1.Rows[index].ItemArray.GetValue(1);
                    D1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Breadstfeeding for Local".
                //hh: The name of form 798a 5b column 08 is "Local Level Expenditures for Breadstfeeding" (elementID: 48129).
                //get the cellvalue of elementID: 48129
                if (table1.Rows[index].ItemArray.GetValue(0).ToString().Equals(hh1))                    
                {
                    sheet.Cells[7 + i, 3].Value = table1.Rows[index].ItemArray.GetValue(1);
                    H1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //Sheet 4 Column 4 "Breastfeeding Total" is the sum of the value of elementids 48125 and 48129
                if (!(D1[i].Equals(0.0) && H1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = D1[i] + H1[i];

                //Sheet 4 Column 5 "Total State" is the sum of the value of elementids 48122, 48123,48124 and 48125
                if (!(A1[i].Equals(0.0) && B1[i].Equals(0.0) && C1[i].Equals(0.0) && D1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 5].Value = A1[i] + B1[i] + C1[i] + D1[i];

                //Sheet 4 Column 6 "Total Local" is the sum of the value of elementids 48126, 48127,48128 and 48129
                if (!(E1[i].Equals(0.0) && F1[i].Equals(0.0) && G1[i].Equals(0.0) && H1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 6].Value = E1[i] + F1[i] + G1[i] + H1[i];

                //Sheet 4 Column 7 "Total Total" is the sum of the value of elementids 48122, 48123,48124, 48125, 48126, 48127,48128 and 48129
                if (!(A1[i].Equals(0.0) && B1[i].Equals(0.0) && C1[i].Equals(0.0) && D1[i].Equals(0.0) && 
                     E1[i].Equals(0.0) && F1[i].Equals(0.0) && G1[i].Equals(0.0) && H1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 7].Value = A1[i] + B1[i] + C1[i] + D1[i] + E1[i] + F1[i] + G1[i] + H1[i];
            }

            i++;
            i++;
            i++;


            sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 8; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
            if (!bo)
                for (int j = 7; j < (8 + i); j++)	// draw border
                    for (int k = 1; k < 8; k++)
                    {
                        sheet.Cells[j, k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
                        sheet.Cells[j, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
                    }

            /*
                 * ***************************************************************************************************
                 * Get the National data for elementlist including elementIDs 48125 and 48129
                 * ***************************************************************************************************
             */
            for (int index2 = 0; index2 < nRowCount3; index2++)
            {

                //The column name in the sheet is "Breadstfeeding for State". 
                //dd: The name of form 798a 5b Column 04 is "State Level Expenditures for Breadstfeeding" (elementID: 48125). 
                //get the cellvalue of elementID: 48125
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(dd1))                  
                {
                    sheet.Cells[7 + i, 2].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    D1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 2].Value));
                }

                //The column name in the sheet is "Breadstfeeding for Local". 
                //hh: The name of form 798a 5b column 08 is "Local Level Expenditures for Breadstfeeding" (elementID: 48129).
                //get the cellvalue of elementID: 48129
                if (table3.Rows[index2].ItemArray.GetValue(0).ToString().Equals(hh1))                   
                {
                    sheet.Cells[7 + i, 3].Value = table3.Rows[index2].ItemArray.GetValue(1);
                    H1[i] = (Convert.ToDouble(sheet.Cells[7 + i, 3].Value));
                }

                //Sheet 4 Column 4 "Breastfeeding Total" is the sum of the value of elementids 48125 and 48129
                if (!(D1[i].Equals(0.0) && H1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 4].Value = D1[i] + H1[i];

                //Sheet 4 Column 5 "Total State" is the sum of the value of elementids 48122, 48123,48124 and 48125
                if (!(A1[i].Equals(0.0) && B1[i].Equals(0.0) && C1[i].Equals(0.0) && D1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 5].Value = A1[i] + B1[i] + C1[i] + D1[i];

                //Sheet 4 Column 6 "Total Local" is the sum of the value of elementids 48126, 48127,48128 and 48129
                if (!(E1[i].Equals(0.0) && F1[i].Equals(0.0) && G1[i].Equals(0.0) && H1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 6].Value = E1[i] + F1[i] + G1[i] + H1[i];

                //Sheet 4 Column 7 "Total Total" is the sum of the value of elementids 48122, 48123,48124, 48125, 48126, 48127,48128 and 48129
                if (!(A1[i].Equals(0.0) && B1[i].Equals(0.0) && C1[i].Equals(0.0) && D1[i].Equals(0.0) && 
                    E1[i].Equals(0.0) && F1[i].Equals(0.0) && G1[i].Equals(0.0) && H1[i].Equals(0.0)))
                    sheet.Cells[7 + i, 7].Value = A1[i] + B1[i] + C1[i] + D1[i] + E1[i] + F1[i] + G1[i] + H1[i];
            }


            /*
            ***********************************************************************************************************
             *                          Sheet 5
             **********************************************************************************************************                          
             */ 

            //get RegionID
            lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(3));

            sheet = createOneSheet();

            for (int index = 0; index < nRowCount; index++)
            {
                //get RegionID and AgencyID
                regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(3));
                agencyId = (string)table1.Rows[index].ItemArray.GetValue(2);

                /*
                 * ******************************************************************************************************
                 * Get the Region data for elementlist including elementIDs 48113,48114,48115,48117, 48118,48119,48122,
                 * 48123,48124,48125,48126,48127,48128, 48129
                 * ******************************************************************************************************
                 */
                if (!lagencyId.Equals(agencyId) || (index == (nRowCount - 1)))
                {
                    lagencyId = agencyId;
                    i++;
                    for (int j = 2; j < 11; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
                    if ((lregionid != regionid) || (index == (nRowCount - 1)))
                    {
                        sheet.Cells[7 + i, 1].Value = regionName[8 + Convert.ToInt32(table1.Rows[index - 1].ItemArray.GetValue(3))];

                        lregionid = regionid;

                        //Sheet 5 Column 2 "Program MGMT State" is the sum of the value of elementids 48113 and 48122
                        if (!(A[i].Equals(0.0) && A1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 2].Value = A[i] + A1[i];

                        //Sheet 5 Column 3 "Program MGMT Local" is the sum of the value of elementids 48117 and 48126
                        if (!(E[i].Equals(0.0) && E1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 3].Value = E[i] + E1[i];

                        //Sheet 5 Column 4 "Program MGMT Total" is the sum of the value of elementids 48113 , 48122, 48117, 48126
                        if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && E[i].Equals(0.0) && E1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 4].Value = A[i] + A1[i] + E[i] + E1[i];

                        //Sheet 5 Column 5 "Client Service State" is the sum of the value of elementids 48114 , 48123
                        if (!(B[i].Equals(0.0) && B1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 5].Value = B[i] + B1[i];

                        //Sheet 5 Column 6 "Client Service Local" is the sum of the value of elementids 48118 , 48127
                        if (!(F[i].Equals(0.0) && F1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 6].Value = F[i] + F1[i];

                        //Sheet 5 Column 7 "Client Service Total" is the sum of the value of elementids 48114 , 48123, 48118 , 48127
                        if (!(B[i].Equals(0.0) && B1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 7].Value = B[i] + B1[i] + F[i] + F1[i];

                        //Sheet 5 Column 8 "Nutrition Education State" is the sum of the value of elementids 48115 , 48124
                        if (!(C[i].Equals(0.0) && C1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 8].Value = C[i] + C1[i];

                        //Sheet 5 Column 9 "Nutrition Education Local" is the sum of the value of elementids 48119, 48128
                        if (!(G[i].Equals(0.0) && G1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 9].Value = G[i] + G1[i];

                        //Sheet 5 Column 10 "Nutrition Education Total" is the sum of the value of elementids 48115 , 48124, 48119, 48128
                        if (!(C[i].Equals(0.0) && C1[i].Equals(0.0) && G[i].Equals(0.0) && G1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 10].Value = C[i] + C1[i] + G[i] + G1[i];

                        Outlay();
                    }


                    if (index != (nRowCount - 1))	//agency name
                    {
                        int ll = ((string)table1.Rows[index].ItemArray.GetValue(5)).Length;
                        if (ll > 21)
                            sheet.Cells[7 + i, 1].Value = ((string)table1.Rows[index].ItemArray.GetValue(5)).Substring(0, 21);
                        else
                            sheet.Cells[7 + i, 1].Value = (string)table1.Rows[index].ItemArray.GetValue(5);
                    }

                 /*
                 * **************************************************************************************************************
                 * Get the Agencies data for elementlist including elementIDs 48113,48114,48115,48117, 48118,48119,
                  * 48122,48123,48124,48125,48126,48127,48128, 48129
                 * ***************************************************************************************************************
                 */
                    if (index != (nRowCount - 1))
                        sheet.Cells[7 + i, 1].Value = (string)table1.Rows[index].ItemArray.GetValue(5);

                    //Sheet 5 Column 2 "Program MGMT State" is the sum of the value of elementids 48113 and 48122
                    if (!(A[i].Equals(0.0) && A1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 2].Value = A[i] + A1[i];

                    //Sheet 5 Column 3 "Program MGMT Local" is the sum of the value of elementids 48117 and 48126
                    if (!(E[i].Equals(0.0) && E1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 3].Value = E[i] + E1[i];

                    //Sheet 5 Column 4 "Program MGMT Total" is the sum of the value of elementids 48113 , 48122, 48117, 48126
                    if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && E[i].Equals(0.0) && E1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 4].Value = A[i] + A1[i] + E[i] + E1[i];

                    //Sheet 5 Column 5 "Client Service State" is the sum of the value of elementids 48114 , 48123
                    if (!(B[i].Equals(0.0) && B1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 5].Value = B[i] + B1[i];

                    //Sheet 5 Column 6 "Client Service Local" is the sum of the value of elementids 48118 , 48127
                    if (!(F[i].Equals(0.0) && F1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 6].Value = F[i] + F1[i];

                    //Sheet 5 Column 7 "Client Service Total" is the sum of the value of elementids 48114 , 48123, 48118 , 48127
                    if (!(B[i].Equals(0.0) && B1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 7].Value = B[i] + B1[i] + F[i] + F1[i];

                    //Sheet 5 Column 8 "Nutrition Education State" is the sum of the value of elementids 48115 , 48124
                    if (!(C[i].Equals(0.0) && C1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 8].Value = C[i] + C1[i];

                    //Sheet 5 Column 9 "Nutrition Education Local" is the sum of the value of elementids 48119, 48128
                    if (!(G[i].Equals(0.0) && G1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 9].Value = G[i] + G1[i];

                    //Sheet 5 Column 10 "Nutrition Education Total" is the sum of the value of elementids 48115 , 48124, 48119, 48128
                    if (!(C[i].Equals(0.0) && C1[i].Equals(0.0) && G[i].Equals(0.0) && G1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 10].Value = C[i] + C1[i] + G[i] + G1[i];
                } 
            }


            /*
                * *********************************************************************************************************************
                * Get the National data for elementlist including elementIDs 48113,48114,48115,48117, 48118,48119,
                 * 48122,48123,48124,48125,48126,48127,48128, 48129
                * *********************************************************************************************************************
                */
            sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 11; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
            if (!bo)
                for (int j = 7; j < (8 + i); j++)	// draw border
                    for (int k = 1; k < 11; k++)
                    {
                        sheet.Cells[j, k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
                        sheet.Cells[j, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
                    }

            //Sheet 5 Column 2 "Program MGMT State" is the sum of the value of elementids 48113 and 48122
            if (!(A[i].Equals(0.0) && A1[i].Equals(0.0)))
                sheet.Cells[7 + i, 2].Value = A[i] + A1[i];

            //Sheet 5 Column 3 "Program MGMT Local" is the sum of the value of elementids 48117 and 48126
            if (!(E[i].Equals(0.0) && E1[i].Equals(0.0)))
                sheet.Cells[7 + i, 3].Value = E[i] + E1[i];

            //Sheet 5 Column 4 "Program MGMT Total" is the sum of the value of elementids 48113 , 48122, 48117, 48126
            if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && E[i].Equals(0.0) && E1[i].Equals(0.0)))
                sheet.Cells[7 + i, 4].Value = A[i] + A1[i] + E[i] + E1[i];

            //Sheet 5 Column 5 "Client Service State" is the sum of the value of elementids 48114 , 48123
            if (!(B[i].Equals(0.0) && B1[i].Equals(0.0)))
                sheet.Cells[7 + i, 5].Value = B[i] + B1[i];

            //Sheet 5 Column 6 "Client Service Local" is the sum of the value of elementids 48118 , 48127
            if (!(F[i].Equals(0.0) && F1[i].Equals(0.0)))
                sheet.Cells[7 + i, 6].Value = F[i] + F1[i];

            //Sheet 5 Column 7 "Client Service Total" is the sum of the value of elementids 48114 , 48123, 48118 , 48127
            if (!(B[i].Equals(0.0) && B1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)))
                sheet.Cells[7 + i, 7].Value = B[i] + B1[i] + F[i] + F1[i];

            //Sheet 5 Column 8 "Nutrition Education State" is the sum of the value of elementids 48115 , 48124
            if (!(C[i].Equals(0.0) && C1[i].Equals(0.0)))
                sheet.Cells[7 + i, 8].Value = C[i] + C1[i];

            //Sheet 5 Column 9 "Nutrition Education Local" is the sum of the value of elementids 48119, 48128
            if (!(G[i].Equals(0.0) && G1[i].Equals(0.0)))
                sheet.Cells[7 + i, 9].Value = G[i] + G1[i];

            //Sheet 5 Column 10 "Nutrition Education Total" is the sum of the value of elementids 48115 , 48124, 48119, 48128
            if (!(C[i].Equals(0.0) && C1[i].Equals(0.0) && G[i].Equals(0.0) && G1[i].Equals(0.0)))
                sheet.Cells[7 + i, 10].Value = C[i] + C1[i] + G[i] + G1[i];


            /*
           ****************************************************************************************************************
            *                          Sheet 6
            ***************************************************************************************************************                          
            */ 

            //get RegionID
            lregionid = Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(3));

            sheet = createOneSheet();

            for (int index = 0; index < nRowCount; index++)
            {
                regionid = Convert.ToInt32(table1.Rows[index].ItemArray.GetValue(3));
                agencyId = (string)table1.Rows[index].ItemArray.GetValue(2);
                if (!lagencyId.Equals(agencyId) || (index == (nRowCount - 1)))
                {
                    lagencyId = agencyId;
                    i++;
                    for (int j = 2; j < 8; j++)
                    {
                        sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
                    }
                    /*
                     * *****************************************************************************************************
                     * Get the Region data for elementlist including elementIDs 48113,48114,48115, 48116, 48117, 48118,48119,
                     * 48120,48122,48123,48124,48125,48126,48127,48128, 48129
                     * ******************************************************************************************************
                     */
                    if ((lregionid != regionid) || (index == (nRowCount - 1)))
                    {
                        sheet.Cells[7 + i, 1].Value = regionName[8 + Convert.ToInt32(table1.Rows[index - 1].ItemArray.GetValue(3))];

                        lregionid = regionid;
                        //Sheet 6 Column 2 "Breastfeeding State" is the sum of the value of elementids 48116 and 48125
                        if (!(D[i].Equals(0.0) && D1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 2].Value = D[i] + D1[i];

                        //Sheet 6 Column 3 "Breastfeeding Local" is the sum of the value of elementids 48120 and 48129
                        if (!(H[i].Equals(0.0) && H1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 3].Value = H[i] + H1[i];

                        //Sheet 6 Column 4 "Breastfeeding Total" is the sum of the value of elementids 48116, 48125, 48120 and 48129
                        if (!(D[i].Equals(0.0) && D1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 4].Value = D[i] + D1[i] + H[i] + H1[i];

                        //Sheet 6 Column 5 "State Total" is the sum of the value of elementids 48113, 48114, 48115,48116, 48122, 48123, 48124 and 48125
                        if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && B[i].Equals(0.0) && B1[i].Equals(0.0)
                            && C[i].Equals(0.0) && C1[i].Equals(0.0) && D[i].Equals(0.0) && D1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 5].Value = A[i] + A1[i] + B[i] + B1[i] + C[i] + C1[i] + D[i] + D1[i];

                        //Sheet 6 Column 6 "Local Total" is the sum of the value of elementids 48117, 48118, 48119,48120, 48126, 48127, 48128 and 48129
                        if (!(E[i].Equals(0.0) && E1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)
                            && G[i].Equals(0.0) && G1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 6].Value = E[i] + E1[i] + F[i] + F1[i] + G[i] + G1[i] + H[i] + H1[i];

                        //Sheet 6 Column 7 "Total  Total" is the sum of the value of elementids 48113, 48114, 48115,48116, 48122, 48123, 48124, 48125, 
                        //48117, 48118, 48119,48120, 48126, 48127, 48128 and 48129
                        if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && B[i].Equals(0.0) && B1[i].Equals(0.0)
                        && C[i].Equals(0.0) && C1[i].Equals(0.0) && D[i].Equals(0.0) && D1[i].Equals(0.0)
                        && E[i].Equals(0.0) && E1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)
                        && G[i].Equals(0.0) && G1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                            sheet.Cells[7 + i, 7].Value = A[i] + A1[i] + B[i] + B1[i] + C[i] + C1[i] + D[i] + D1[i] + E[i] + E1[i] + F[i] + F1[i] + G[i] + G1[i] + H[i] + H1[i];

                        Outlay();
                    }

                    if (index != (nRowCount - 1))
                    {
                        int ll = ((string)table1.Rows[index].ItemArray.GetValue(5)).Length;
                        if (ll > 21)
                            sheet.Cells[7 + i, 1].Value = ((string)table1.Rows[index].ItemArray.GetValue(5)).Substring(0, 21);
                        else
                            sheet.Cells[7 + i, 1].Value = (string)table1.Rows[index].ItemArray.GetValue(5);
                    }

                    if (index == (nRowCount - 1))
                    {
                        i--;
                        i--;
                        i--;
                    }


                    /*
                     * ***************************************************************************************************
                     * Get the Agencies data for elementlist including elementIDs 48113,48114,48115, 48116, 48117, 48118,
                     * 48119,48120,48122,48123,48124,48125,48126,48127,48128, 48129
                     * ***************************************************************************************************
                     */

                    //Sheet 6 Column 2 "Breastfeeding State" is the sum of the value of elementids 48116 and 48125
                    if (!(D[i].Equals(0.0) && D1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 2].Value = D[i] + D1[i];

                    //Sheet 6 Column 3 "Breastfeeding Local" is the sum of the value of elementids 48120 and 48129
                    if (!(H[i].Equals(0.0) && H1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 3].Value = H[i] + H1[i];

                    //Sheet 6 Column 4 "Breastfeeding Total" is the sum of the value of elementids 48116, 48125, 48120 and 48129
                    if (!(D[i].Equals(0.0) && D1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 4].Value = D[i] + D1[i] + H[i] + H1[i];

                    //Sheet 6 Column 5 "State Total" is the sum of the value of elementids 48113, 48114, 48115,48116, 48122, 48123, 48124 and 48125
                    if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && B[i].Equals(0.0) && B1[i].Equals(0.0)
                        && C[i].Equals(0.0) && C1[i].Equals(0.0) && D[i].Equals(0.0) && D1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 5].Value = A[i] + A1[i] + B[i] + B1[i] + C[i] + C1[i] + D[i] + D1[i];

                    //Sheet 6 Column 6 "Local Total" is the sum of the value of elementids 48117, 48118, 48119,48120, 48126, 48127, 48128 and 48129
                    if (!(E[i].Equals(0.0) && E1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)
                        && G[i].Equals(0.0) && G1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 6].Value = E[i] + E1[i] + F[i] + F1[i] + G[i] + G1[i] + H[i] + H1[i];

                    //Sheet 6 Column 7 "Total  Total" is the sum of the value of elementids 48113, 48114, 48115,48116, 48122, 48123, 48124, 48125, 
                    //48117, 48118, 48119,48120, 48126, 48127, 48128 and 48129
                    if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && B[i].Equals(0.0) && B1[i].Equals(0.0)
                        && C[i].Equals(0.0) && C1[i].Equals(0.0) && D[i].Equals(0.0) && D1[i].Equals(0.0)  
                        &&E[i].Equals(0.0) && E1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)
                        && G[i].Equals(0.0) && G1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                        sheet.Cells[7 + i, 7].Value = A[i] + A1[i] + B[i] + B1[i] + C[i] + C1[i] + D[i] + D1[i] + E[i] + E1[i] + F[i] + F1[i] + G[i] + G1[i] + H[i] + H1[i];
                }
            }

            i++;
            i++;
            i++;

            /*
                    * ***************************************************************************************************
                    * Get the National data for elementlist including elementIDs 48113,48114,48115, 48116, 48117, 48118,
                    * 48119,48120,48122, 48123,48124,48125,48126,48127,48128, 48129
                    * ***************************************************************************************************
                    */
            sheet.Cells[7 + i, 1].Value = "NATIONAL TOTAL";
            for (int j = 2; j < 8; j++)
            {
                sheet.Cells[7 + i, j].Format = sheet.Cells[8, j].Format;
            }
            if (!bo)
                for (int j = 7; j < (8 + i); j++)	// draw border
                    for (int k = 1; k < 8; k++)
                    {
                        sheet.Cells[j, k].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
                        sheet.Cells[j, k].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[6, 1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
                    }
            //Sheet 6 Column 2 "Breastfeeding State" is the sum of the value of elementids 48116 and 48125
            if (!(D[i].Equals(0.0) && D1[i].Equals(0.0)))
                sheet.Cells[7 + i, 2].Value = D[i] + D1[i];

            //Sheet 6 Column 3 "Breastfeeding Local" is the sum of the value of elementids 48120 and 48129
            if (!(H[i].Equals(0.0) && H1[i].Equals(0.0)))
                sheet.Cells[7 + i, 3].Value = H[i] + H1[i];

            //Sheet 6 Column 4 "Breastfeeding Total" is the sum of the value of elementids 48116, 48125, 48120 and 48129
            if (!(D[i].Equals(0.0) && D1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                sheet.Cells[7 + i, 4].Value = D[i] + D1[i] + H[i] + H1[i];

            //Sheet 6 Column 5 "State Total" is the sum of the value of elementids 48113, 48114, 48115,48116, 48122, 48123, 48124 and 48125
            if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && B[i].Equals(0.0) && B1[i].Equals(0.0)
                && C[i].Equals(0.0) && C1[i].Equals(0.0) && D[i].Equals(0.0) && D1[i].Equals(0.0)))
                sheet.Cells[7 + i, 5].Value = A[i] + A1[i] + B[i] + B1[i] + C[i] + C1[i] + D[i] + D1[i];

            //Sheet 6 Column 6 "Local Total" is the sum of the value of elementids 48117, 48118, 48119,48120, 48126, 48127, 48128 and 48129
            if (!(E[i].Equals(0.0) && E1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)
                && G[i].Equals(0.0) && G1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                sheet.Cells[7 + i, 6].Value = E[i] + E1[i] + F[i] + F1[i] + G[i] + G1[i] + H[i] + H1[i];

            //Sheet 6 Column 7 "Total  Total" is the sum of the value of elementids 48113, 48114, 48115,48116, 48122, 48123, 48124, 48125, 
            //48117, 48118, 48119,48120, 48126, 48127, 48128 and 48129
            if (!(A[i].Equals(0.0) && A1[i].Equals(0.0) && B[i].Equals(0.0) && B1[i].Equals(0.0)
                  && C[i].Equals(0.0) && C1[i].Equals(0.0) && D[i].Equals(0.0) && D1[i].Equals(0.0) 
                  && E[i].Equals(0.0) && E1[i].Equals(0.0) && F[i].Equals(0.0) && F1[i].Equals(0.0)
                  && G[i].Equals(0.0) && G1[i].Equals(0.0) && H[i].Equals(0.0) && H1[i].Equals(0.0)))
                sheet.Cells[7 + i, 7].Value = A[i] + A1[i] + B[i] + B1[i] + C[i] + C1[i] + D[i] + D1[i] + E[i] + E1[i] + F[i] + F1[i] + G[i] + G1[i] + H[i] + H1[i];

        } 

        //create sheet
        private SAWorksheet createOneSheet()
        {
            i = 0;	//reset row index
            la = true;
            lb = true;
            lagencyId = "";
            sheetNumber++;
            SAWorksheet sheet = xlApp.Worksheets[sheetNumber];
            sheet.ShowGridlines = 0;
            sheet.Cells[3, 2].Value = "FOR FISCAL YEAR " + cy;
            if (bo)
            {
                sheet.Cells[53, 2].Value = "FOR FISCAL YEAR " + cy;
                sheet.Cells[104, 2].Value = "FOR FISCAL YEAR " + cy;
                sheet.Cells[51, 10].Value = reportDate;
                sheet.Cells[52, 10].Value = reportTime;
                sheet.Cells[102, 10].Value = reportDate;
                sheet.Cells[103, 10].Value = reportTime;
            }
            sheet.Cells[1, 10].Value = reportDate;
            sheet.Cells[2, 10].Value = reportTime;
            return sheet;
        }

        //get all data of elementLists 
        //48113,48114,48115,48116,48117,48118,48119,48120,48122,48123,48124,48125,48126,48127,48128,48129
        //for every agency
        private string GetData(string locationId, int cyMonth)
        {
            StringBuilder sql = new StringBuilder(@" 
				select ElementId, CellValue,TM.AgencyId, TM.RegionID, TR.Name, TA.Shortname,TM.StateID  
                from S3..TMeasure048 TM
                inner join TState TS
                on TM.StateId=TS.StateId 
                inner join TAgency TA
                on TM.AgencyId=TA.AgencyId and TS.StateId=TA.StateId 
                Inner join TRegion TR
                on TM.RegionId=TR.RegionId and TS.RegionId=TR.RegionId                 
                where ElementId in (48113,48114,48115,48116,48117,48118,48119,48120,48122,48123,48124,48125,48126,48127,48128,48129) 
                and CYMonth=$CM$  $AGENCYID$ 
                order by TM.regionid,TM.agencyid, TM.elementID      
				");
            sql.Replace("$CM$", cyMonth.ToString());

            if (Convert.ToInt32(locationId) == 0)	//US 
                sql.Replace("$AGENCYID$", "");
            else if (Convert.ToInt32(locationId) < 0)	//Region
                sql.Replace("$AGENCYID$", "and TM.REGIONID =" + locationId);
            else
                sql.Replace("$AGENCYID$", "and TM.STATEID =" + locationId);
           
            return sql.ToString();
        }


        //get the values for Region or US total
        //elements(48113,48114,48115,48116,48117,48118,48119,48120,48122,48123,48124,48125,48126,48127,48128,48129)
        private string GetTotalData(string locationId, int cyMonth)
        {
            StringBuilder sql = new StringBuilder(@" 
				   select ElementID, SUM(cellvalue) as cellValue
                   from S3..TMeasure048
                   where ElementId in (48113,48114,48115,48116,48117,48118,48119,48120,48122,48123,48124,48125,48126,48127,48128,48129) 
                         and  CYMonth=$CM$  $AGENCYID$                    
                   group by elementID
                   order by elementID
				");
            sql.Replace("$CM$", cyMonth.ToString());
            if (Convert.ToInt32(locationId) == 0)	//US 
                sql.Replace("$AGENCYID$", "");
            else if (Convert.ToInt32(locationId) < 0)	//Region
                sql.Replace("$AGENCYID$", "and REGIONID =" + locationId);
            else
                sql.Replace("$AGENCYID$", "and STATEID =" + locationId);
            return sql.ToString();
        }

        protected void Outlay()
        {
            if ((regionid == -4) && lb && bo)
            {
                i = 49;						//start second page
                lb = false;
            }
            if ((regionid == -2) && la && bo)
            {
                i = 100;						//start third page
                la = false;
            }
            i++;
            i++;
        }



        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            cy = Convert.ToInt32(timeIn[0]);	//fisical year

            cyMonth = Convert.ToInt32(cy.ToString() + "09");	//forcymonth

        }



        protected override void GetLocationList()
        {
            string[] locationIn = this.LocationIn.Split(new Char[] { ',' });
            this.LocationList = locationIn[0].ToString();
            locationId = locationIn[0].ToString();
        }

    }
}