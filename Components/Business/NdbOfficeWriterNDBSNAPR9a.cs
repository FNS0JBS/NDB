using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBSNAPR9a : NdbOfficeWriterReport
    {
         public NdbOfficeWriterNDBSNAPR9a()
        {
            this.ReportName = "NDBSNAPR9a";
        }
         public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
         {
             int iQuarter = 0;
             int iTotalQuarter = 1;
             List<int> listCYMonthStart = new List<int>();
             List<int> listCYMonthEnd = new List<int>();
             int CutoffTime;
             string year = string.Empty;
             ExcelApplication xla = new ExcelApplication();
             string templatePath = string.Empty; 
             int iBeginForCYMonth = 0;
             int iBeginQuarterMonth = 0;
             int iEndForCYMonth = 0;
             int iFstQuarterStartMonth = 0;
             int iFstQuarterEndMonth = 0;
             DataSet dsDataTextRow = new DataSet();
             string strSqlDataTextRowCount = string.Empty;
             string strSqlDataTextRowCount1 = string.Empty; //Q2,Q3 and Q4 Query
             string strSqlDataTextRowCount2 = string.Empty; //Program Activity YTD
             string FiscalYearandQuarter = string.Empty;
             string Location = this.LocationIn.Split(new Char[]{','})[0];;
             string Loc = String.Empty;
             string strRegion = String.Empty;
             string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
           
             if (timeIn[0].Length == 6)
             {
                 year = timeIn[0].Substring(0, 4);
                 FiscalYearandQuarter = "Fiscal Year " + year;
                 iFstQuarterStartMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10;
                 iFstQuarterEndMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12;
                 iBeginForCYMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10;
                 if (timeIn[0].IndexOf("Q") > -1)
                 {
                     switch (timeIn[0].Substring(4, 2).ToUpper())
                     {
                         case "Q1":
                             iBeginQuarterMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10;
                             iEndForCYMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12;
                             iQuarter = 1;
                             break;
                         case "Q2":
                             iBeginQuarterMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 01;
                             iEndForCYMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 03;
                             iQuarter = 2;
                             break;
                         case "Q3":
                             iBeginQuarterMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 04;
                             iEndForCYMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 06;
                             iQuarter = 3;
                             break;
                         case "Q4":
                             iBeginQuarterMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 07;
                             iEndForCYMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 09;
                             iQuarter = 4;
                             break;
                     }

                 }
             }
             else if (timeIn[0].Length == 4)
             {
                 year = timeIn[0];
                 FiscalYearandQuarter = "Fiscal Year " + year;
                 iQuarter = 5;
                 CutoffTime = GetReportCutOffTime();
                 if (CutoffTime > (Convert.ToInt32(year) * 100 + 09))
                 {
                     CutoffTime = Convert.ToInt32(year) * 100 + 09;
                 }
                 iFstQuarterStartMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10;
                 iFstQuarterEndMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12;
                 iBeginForCYMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10;
                 if (CutoffTime % 100 < 4)
                 {
                     iTotalQuarter = 2;
                     listCYMonthStart.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10);
                     listCYMonthStart.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 01);
                     listCYMonthEnd.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12);
                     listCYMonthEnd.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 03);
                     iEndForCYMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 03;
                 }
                 else if (CutoffTime % 100 < 7)
                 {
                     iTotalQuarter = 3;
                     listCYMonthStart.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10);
                     listCYMonthStart.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 01);
                     listCYMonthStart.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 04);
                     listCYMonthEnd.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12);
                     listCYMonthEnd.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 03);
                     listCYMonthEnd.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 06);
                     iEndForCYMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 06;
                 }
                 else if (CutoffTime % 100 < 10)
                 {
                     iTotalQuarter = 4;
                     listCYMonthStart.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10);
                     listCYMonthStart.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 01);
                     listCYMonthStart.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 04);
                     listCYMonthStart.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 07);
                     listCYMonthEnd.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12);
                     listCYMonthEnd.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 03);
                     listCYMonthEnd.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 06);
                     listCYMonthEnd.Add(Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 09);
                     iEndForCYMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 09;
                 }
                 else
                 {
                     iTotalQuarter = 1;
                     listCYMonthStart.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 10);
                     listCYMonthEnd.Add((Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12);
                     iEndForCYMonth = (Convert.ToInt32(timeIn[0].Substring(0, 4)) - 1) * 100 + 12;
                 }
             }



             string reportDateTime = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy") + " Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
             if (Location.Equals("0"))
             {
                 strRegion = "Region:U.S";
                 Loc = "";
             }
             else
             {

                 strRegion = "Region:" + GetRegionName(Location);
                 Loc = "RegionID=" + Location;
             }


            if (Convert.ToInt32(year) > 2021)
            {
                if (iQuarter == 1)
                {

                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q1FY22.xlsx";
                }
                else if (iQuarter == 2)
                {

                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q2FY22.xlsx";

                }
                else if (iQuarter == 3)
                {

                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q3FY22.xlsx";

                }
                else if (iQuarter == 4)
                {
                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q4FY22.xlsx";

                }
                else if (iQuarter == 5)
                {
                    //if (iTotalQuarter == 1)
                    //{

                    //    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_FY22Q1.xlsx";
                    //}
                    //else if (iTotalQuarter == 2)
                    //{
                    //    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_FY22Q2.xlsx";
                    //}
                    //else if (iTotalQuarter == 3)
                    //{
                    //    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_FY22Q3.xlsx";

                    //}
                    //else
                    //{
                        templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9aFY22.xlsx";
                    //}

                }
            }
            else
            {
                if (iQuarter == 1)
                {

                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q1.xlsx";
                }
                else if (iQuarter == 2)
                {

                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q2.xlsx";

                }
                else if (iQuarter == 3)
                {

                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q3.xlsx";

                }
                else if (iQuarter == 4)
                {
                    templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_Q4.xlsx";

                }
                else if (iQuarter == 5)
                {
                    if (iTotalQuarter == 1)
                    {

                        templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_FYQ1.xlsx";
                    }
                    else if (iTotalQuarter == 2)
                    {
                        templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_FYQ2.xlsx";
                    }
                    else if (iTotalQuarter == 3)
                    {
                        templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a_FYQ3.xlsx";

                    }
                    else
                    {
                        templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPR9a.xlsx";
                    }

                }
            }

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt3 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(templatePath);
            if (iQuarter < 5)
             {
                 dsDataTextRow = GetIndividualQuarterSet(iBeginQuarterMonth, iEndForCYMonth, iQuarter, Loc);
                 //if (iQuarter == 4)
                 //{
                 //    xlt.BindCellData(FiscalYearandQuarter + " Quarer " + iQuarter.ToString(), "FiscalYearandQuarter" + iQuarter.ToString(), xlt.CreateDataBindingProperties());
                 //    xlt.BindCellData(reportDateTime, "ReportDateTime", xlt.CreateDataBindingProperties());
                 //    xlt.BindCellData(strRegion, "Region", xlt.CreateDataBindingProperties());
                 //    xlt.BindData(dsDataTextRow, "DataSetQ" + iQuarter.ToString(), xlt.CreateDataBindingProperties());
                 //    xlt.PreserveStrings=true; 
                 //    xlt.Process();
                 //    Workbook wb = xla.Open(xlt);
                 //    Worksheet ws = wb.Worksheets[1];
                    
                 //    DataSet dsComponentColumn = GetComponentColumn(iBeginForCYMonth, iEndForCYMonth, Loc);
                 //    DataSet dsComponentColumnDesc = GetComponentDescription(iBeginForCYMonth, iEndForCYMonth, Loc);

                 //    if (dsComponentColumnDesc.Tables[0].Rows.Count == 0)
                 //    {
                 //        SetUpComponentWSWithoutRecord(wb, ws, reportDateTime, strRegion, FiscalYearandQuarter, 4);
                 //        DataSet dsState = GetStateSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                 //        DataBindingProperties dataProps = xlt.CreateDataBindingProperties();
                 //        xlt2.Open(xla, wb);
                 //        xlt2.BindData(dsState, "ComponentSource", dataProps);
                 //    }
                 //    else
                 //    {
                 //        if(Convert.ToInt32(year)<2018)
                 //           SetUpComponentWorksheet(wb, ws, dsComponentColumn, dsComponentColumnDesc, reportDateTime, strRegion, FiscalYearandQuarter, 4);
                 //        else if(Convert.ToInt32(year) < 2022)
                 //           SetUpComponentWorksheetFY2018(wb, ws, dsComponentColumn, dsComponentColumnDesc, reportDateTime, strRegion, FiscalYearandQuarter, 4);
                 //        else
                 //           SetUpComponentWorksheetFY2022(wb, ws, dsComponentColumn, dsComponentColumnDesc, reportDateTime, strRegion, FiscalYearandQuarter, 4);

                 //       DataBindingProperties dataProps = xlt.CreateDataBindingProperties();
                 //        DataSet dsComponent = GetDynamicalComponentSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                 //        xlt2.Open(xla, wb);
                 //        xlt2.BindData(dsComponent, "ComponentSource", dataProps);
                 //    }
                 //}
                 //else
                 //{
                     xlt.BindCellData(FiscalYearandQuarter + " Quarer " + iQuarter.ToString(), "FiscalYearandQuarter" + iQuarter.ToString(), xlt.CreateDataBindingProperties());
                     xlt.BindCellData(reportDateTime, "ReportDateTime", xlt.CreateDataBindingProperties());
                     xlt.BindCellData(strRegion, "Region", xlt.CreateDataBindingProperties());
                     xlt.BindData(dsDataTextRow, "DataSetQ" + iQuarter.ToString(), xlt.CreateDataBindingProperties());
                     xlt.PreserveStrings = true;
                     xlt.Process();
                     xlt2 = xlt;
                 //}
             }
             else if (iQuarter == 5)
             {
                DataSet dsOtherD = GetOtherD(iBeginForCYMonth, iEndForCYMonth, Loc);

                DataSet[] ds = new DataSet[iTotalQuarter];
                 for (int i = 0; i < iTotalQuarter; i++)
                 {
                     ds[i] = GetIndividualQuarterSet(listCYMonthStart[i], listCYMonthEnd[i], i + 1, Loc);
                 }

                DataSet dsProgramActivity = new DataSet();

                if (Convert.ToInt32(year) > 2021)
                    dsProgramActivity = GetProgramAcitivitySetFY22(iBeginForCYMonth, iEndForCYMonth, iFstQuarterStartMonth, iFstQuarterEndMonth, Loc);
                else
                    dsProgramActivity = GetProgramAcitivitySet(iBeginForCYMonth, iEndForCYMonth, iFstQuarterStartMonth, iFstQuarterEndMonth, Loc);
                xlt.BindCellData(strRegion, "Region", xlt.CreateDataBindingProperties());
                xlt.BindCellData(reportDateTime, "ReportDateTime", xlt.CreateDataBindingProperties());

                for (int i = 1; i <= iTotalQuarter; i++)
                 {
                     xlt.BindCellData(FiscalYearandQuarter + " Quarter " + i.ToString(), "FiscalYearandQuarter" + i.ToString(), xlt.CreateDataBindingProperties());

                     xlt.BindData(ds[i - 1], "DataSetQ" + i.ToString(), xlt.CreateDataBindingProperties());

                 }

                if (dsOtherD.Tables[0].Rows.Count == 0)
                {
                    DataSet dsState = GetStateSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                    xlt.BindData(dsState, "dsOther", xlt.CreateDataBindingProperties());
                }
                else
                {
                    DataSet dsOther = GetDynamicalOtherSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                    xlt.BindData(dsOther, "dsOther", xlt.CreateDataBindingProperties());
                }

                xlt.BindCellData(FiscalYearandQuarter + ",Year to Quarter " + iTotalQuarter.ToString(), "FiscalYearandQuarter5", xlt.CreateDataBindingProperties());
                xlt.BindData(dsProgramActivity, "DataSetQ5", xlt.CreateDataBindingProperties());
                xlt.PreserveStrings = true;
                xlt.Process();
                Workbook wb = xla.Open(xlt);
                Worksheet ws = wb.Worksheets[iTotalQuarter+1];

                DataSet dsComponentColumn = GetComponentColumn(iBeginForCYMonth, iEndForCYMonth, Loc);
                DataSet dsComponentColumnDesc = GetComponentDescription(iBeginForCYMonth, iEndForCYMonth, Loc);

                if (dsComponentColumnDesc.Tables[0].Rows.Count == 0)
                 {
                     SetUpComponentWSWithoutRecord(wb, ws, reportDateTime, strRegion, FiscalYearandQuarter, iTotalQuarter);
                     DataSet dsState=GetStateSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                     DataBindingProperties dataProps = xlt.CreateDataBindingProperties();
                     xlt2.Open(xla, wb);
                     xlt2.BindData(dsState, "ComponentSource", dataProps);
                 }
                 else
                 {
                    if (Convert.ToInt32(year) < 2018)
                        SetUpComponentWorksheet(wb, ws, dsComponentColumn, dsComponentColumnDesc, reportDateTime, strRegion, FiscalYearandQuarter, iTotalQuarter);
                    else if (Convert.ToInt32(year) < 2022)
                        SetUpComponentWorksheetFY2018(wb, ws, dsComponentColumn, dsComponentColumnDesc, reportDateTime, strRegion, FiscalYearandQuarter, iTotalQuarter);
                    else
                    {
                        SetUpComponentWorksheetFY2022(wb, ws, dsComponentColumn, dsComponentColumnDesc, reportDateTime, strRegion, FiscalYearandQuarter, iTotalQuarter);
                    }

                    DataBindingProperties dataProps = xlt.CreateDataBindingProperties();
                    DataSet dsComponent = GetDynamicalComponentSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                    DataSet dsCMS = GetDynamicalCMSSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                    xlt2.Open(xla, wb);
                    xlt2.BindData(dsComponent, "ComponentSource", dataProps);
                   
                }

                xlt2.Process();
                Workbook wb2 = xla.Open(xlt2);

                if (Convert.ToInt32(year) > 2021)
                {
                    
                    Worksheet ws2 = wb2.Worksheets[iTotalQuarter + 2];
                    DataSet dsCMSColumn = GetCMSColumn(iBeginForCYMonth, iEndForCYMonth, Loc);
                    DataSet dsCMSColumnDesc = GetCMSDescription(iBeginForCYMonth, iEndForCYMonth, Loc);
                    DataBindingProperties dataProps = xlt.CreateDataBindingProperties();
                    
                    if (dsCMSColumnDesc.Tables[0].Rows.Count == 0)
                    {

                        DataSet dsState = GetStateSet(iBeginForCYMonth, iEndForCYMonth, Loc); SetUpCMSWSWithoutRecord(wb2, ws2, reportDateTime, strRegion, FiscalYearandQuarter, iTotalQuarter);
                        xlt3.Open(xla, wb2);
                        xlt3.BindData(dsState, "CMSSource", dataProps);
                    }
                    else
                    {
                        SetUpCMSWorksheetFY2022(wb2, ws2, dsCMSColumn, dsCMSColumnDesc, reportDateTime, strRegion, FiscalYearandQuarter, iTotalQuarter);
                        DataSet dsCMS = GetDynamicalCMSSet(iBeginForCYMonth, iEndForCYMonth, Loc);
                        xlt3.Open(xla, wb2);
                        xlt3.BindData(dsCMS, "CMSSource", dataProps);
                    }
                }

            }
            if (Convert.ToInt32(year) > 2021&&(iQuarter >4))
                return xlt3;
            else
                return xlt2;


        }
        protected override void GetTimeList()
         {
            
            
         }

         protected override void GetLocationList()
         {

         }
         protected DataSet GetStateSet(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
         {
             StringBuilder strBuild = new StringBuilder();
             strBuild.Append(@"select TS.name as State 
					            from TAgency_program_formWhen  TAPF
					            inner join TAgency  TA 
					            on TAPF.AgencyId=TA.AgencyID 
					            inner join TState TS
					            on TS.Stateid=TA.StateId $LOC$
					            where TAPF.ProgramId='SNAP-OP' and TAPF.formid='583' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)"
                             );
             strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
             strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
             if (Loc.Length == 0)
             {

                 strBuild.Replace("$LOC$", Loc);
             }
             else
             {
                 strBuild.Replace("$LOC$", " And " + Loc);
             }
             return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
         }

         protected void SetUpComponentWSWithoutRecord(Workbook wb, Worksheet ws,  string reportDateTime, string strRegion, string FiscalYearandQuarter, int iTotalQuarter)
         {
              int firstCol = 0;
              int firstRow = 8;
              ws[0, 15].Value = reportDateTime;
              ws[4, 0].Value = strRegion;
              ws[3, 0].Value = FiscalYearandQuarter + ",Year to Quarter " + iTotalQuarter.ToString();
              ws[firstRow, firstCol].Value = "State";
              ws[firstRow - 1, 1].Value = "Component";
              //for Total format 
              Area ar2 = ws.CreateArea(firstRow + 3, 1, 1, 1);
              CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
              properties.CopyFormatting = true;
              //Get Total Description 
              ws.CopyPaste(firstRow - 1, firstCol +2, ar2, properties);
              Area ar4 = ws.CreateArea(firstRow - 1, firstCol + 2, 3, 1);
              ws[firstRow, firstCol + 2].Value = "Total";
              ar4.MergeCells();
              ws[firstRow, firstCol + 2].Style.Font.Size = 14;
              ws[firstRow, firstCol + 2].Style.Font.Italic = true;
              string curMarker = String.Format("%%={0}.{1}", "ComponentSource", "State");
              ws[firstRow + 2, firstCol].Value = curMarker;


         }


        protected void SetUpCMSWSWithoutRecord(Workbook wb, Worksheet ws, string reportDateTime, string strRegion, string FiscalYearandQuarter, int iTotalQuarter)
        {
            int firstCol = 0;
            int firstRow = 8;
            ws[0, 15].Value = reportDateTime;
            ws[4, 0].Value = strRegion;
            ws[3, 0].Value = FiscalYearandQuarter + ",Year to Quarter " + iTotalQuarter.ToString();
            ws[firstRow, firstCol].Value = "State";
            ws[firstRow - 1, 1].Value = "CMS";
          
            //for Total format 
            Area ar2 = ws.CreateArea(firstRow + 3, 1, 1, 1);
            CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
            properties.CopyFormatting = true;
            //Get Total Description 
            ws.CopyPaste(firstRow - 1, firstCol + 2, ar2, properties);
            Area ar4 = ws.CreateArea(firstRow - 1, firstCol + 2, 3, 1);
            ws[firstRow, firstCol + 2].Value = "Total";
            ar4.MergeCells();
            ws[firstRow, firstCol + 2].Style.Font.Size = 14;
            ws[firstRow, firstCol + 2].Style.Font.Italic = true;
            string curMarker = String.Format("%%={0}.{1}", "CMSSource", "State");
            ws[firstRow + 2, firstCol].Value = curMarker;


        }


        //CR 2556 - the new form version of 583 changed format of report
        protected void SetUpComponentWorksheetFY2022(Workbook wb, Worksheet ws, DataSet dsComponentColumn, DataSet dsComponentColumnDesc, string reportDateTime, string strRegion, string FiscalYearandQuarter, int iTotalQuarter)
        {
            int firstCol = 1;
            int firstRow = 8;   //where Parent component category is.
            int ColumnCount = dsComponentColumn.Tables[0].Rows.Count;
            int ColumnDesCount = dsComponentColumnDesc.Tables[0].Rows.Count;
            string formulaTotal = "";    //AllTotal = TotalWB + TotalEP + all the others(n/a) ex: sum(A2,B2,F2,E2,...)
            //get Generate Report time
            ws[0, 15].Value = reportDateTime;
            ws[4, 0].Value = strRegion;
            ws[3, 0].Value = FiscalYearandQuarter + ",Year to Quarter " + iTotalQuarter.ToString();
            ws[firstRow, firstCol - 1].Value = "State";

            //insert row for component code.
            ws.InsertRow(firstRow + 1);

            CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
            properties.CopyFormatting = true;

            Dictionary<string, Dictionary<string, string>> dic = new Dictionary<string, Dictionary<string, string>>();
            //dic.Add("IA", new Dictionary<string, string>());
            dic.Add("WB", new Dictionary<string, string>());
            dic.Add("EP", new Dictionary<string, string>());
            dic.Add("n/a", new Dictionary<string, string>());

            string wblo = "";   //WB - Other
            string wblos = "";   //WBSUB - Other
            string epo = "";    //EPO - Other
            for (int i = 0; i < ColumnDesCount; i++)
            {
                DataRow dr = dsComponentColumnDesc.Tables[0].Rows[i];
                //quick and dirty way to decide which parent category components belong to. 
                //if (dr[0].ToString().StartsWith("IA"))
                //    dic["IA"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString());
                if (dr[0].ToString().StartsWith("WB"))
                {
                    if (dr[0].ToString().Trim() == "WBLO") { wblo = dr["description"].ToString().Substring(19); continue; }
                    if (dr[0].ToString().Trim() == "WBLO-SUB") { wblos = dr["description"].ToString().Substring(19); continue; }
                    string LID  = dr["lookupId"].ToString().Replace("-", string.Empty);
                    dic["WB"].Add(LID.ToString().Trim(), dr["description"].ToString().Substring(19));
                }
                else if (dr[0].ToString().StartsWith("EP"))
                {
                    if (dr[0].ToString().Trim() == "EPO") { epo = dr["description"].ToString().Substring(13); continue; }
                    dic["EP"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString().Substring(13));
                }
                else
                    dic["n/a"].Add(dr["lookupId"].ToString(), dr["description"].ToString());

            }
            //put Others at the end of each category.
            if (wblo.Length > 0) dic["WB"].Add("WBLO", wblo);
            if (wblos.Length > 0) dic["WB"].Add("WBLOSUB", wblos);
            if (epo.Length > 0) dic["EP"].Add("EPO", epo);


            int cnt = 0;    //column count on Excel
            string curMarker;
            string parentCategory;
            string componentCode;
            Area area;
            Cell cell;
            Color backgroundcolor;
            Style style;
            string numberFormat = wb.NumberFormat.CreateNumber(0, true, true, true, false, null);   //for all numbers in #,##0 format, ex: 123,000
            ws[firstRow + 3, 0].Value = "%%=ComponentSource.State";  //State Code in the first column
            //merge title row based on number of columns -- "Components" 
            ws[firstRow - 1, firstCol].Value = "Components";
            //int totalCol = dic["IA"].Keys.Count + (dic["IA"].Keys.Count > 0 ? 1 : 0) +
            int totalCol = dic["WB"].Keys.Count + (dic["WB"].Keys.Count > 0 ? 1 : 0) +
                        dic["EP"].Keys.Count + (dic["EP"].Keys.Count > 0 ? 1 : 0) +
                        dic["n/a"].Keys.Count;

            area = ws.CreateArea(firstRow - 1, firstCol, 1, totalCol);
            area.MergeCells();

            //looping through each parent category
            for (int i = 0; i < dic.Count; i++)
            {
                Dictionary<string, string> dic2 = dic[dic.Keys.ElementAt(i)];
                if (dic2.Count > 0)
                {
                    parentCategory = dic.Keys.ElementAt(i); //IA,WB,EP or n/a

                    //backgroundcolor = parentCategory == "IA" ? wb.Palette.GetClosestColor(217, 217, 217) :
                    backgroundcolor = parentCategory == "WB" ? wb.Palette.GetClosestColor(197, 217, 241) :
                        parentCategory == "EP" ? wb.Palette.GetClosestColor(216, 228, 188) :
                        parentCategory == "n/a" ? wb.Palette.GetClosestColor(204, 192, 218) : wb.Palette.GetClosestColor(0, 0, 0);

                    //increase row height of first row. 
                    RowProperties rowProperties = ws.GetRowProperties(firstRow);
                    rowProperties.Height = 60;
                    cell = ws[firstRow, firstCol + cnt];
                    //cell.Value = parentCategory == "IA" ? "Intake Action" :
                   cell.Value = parentCategory == "WB" ? "Work-Based Learning" :
                        parentCategory == "EP" ? "Educational Programs" : ""; //component category header

                    cell.Style.Font.Bold = true;
                    cell.Style.Font.Italic = true;
                    cell.Style.HorizontalAlignment = Style.HAlign.Center;
                    cell.Style.VerticalAlignment = Style.VAlign.Center;
                    cell.Style.BackgroundColor = backgroundcolor;
                    cell.Style.Font.Color = Color.SystemColor.Black;
                    cell.Style.WrapText = true;

                    //if (parentCategory == "IA")
                    //{
                    //    cell.Value += "\nFor Informational Purposes Only - Not Included in \"All Total\"";
                    //    CharacterRun charrun = cell.GetCharacters(13);
                    //    charrun.Font.Color = wb.Palette.GetClosestColor(192, 0, 0);
                    //    charrun.Font.Size = 8;
                    //}

                    //merge parent category cells (also include Total column, except n/a category)
                    area = ws.CreateArea(firstRow, firstCol + cnt, 1, dic2.Count + (parentCategory == "n/a" ? 0 : 1));
                    area.MergeCells();

                    for (int j = 0; j < dic2.Count; j++)
                    {
                        componentCode = dic2.Keys.ElementAt(j);
                        componentCode = componentCode.Replace("-", string.Empty);
                        curMarker = String.Format("%%={0}.{1}", "ComponentSource", componentCode);

                        //component code
                        cell = ws[firstRow + 1, firstCol + cnt];

                        if (componentCode.Length>3&&componentCode.Substring(componentCode.Length - 3).Equals("SUB"))
                            cell.Value = componentCode.Substring(0, componentCode.Length - 3) + "-SUB";
                        else 
                            cell.Value = componentCode;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.Font.Bold = true;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;
                        cell.Style.Font.Name = "Arial";
                        //description
                        cell = ws[firstRow + 2, firstCol + cnt];

                        cell.Value = dic2[componentCode];
                        cell.Style.Font.Name = "Arial Narrow";
                        cell.Style.Font.Size = 10;
                        cell.Style.Font.Italic = true;
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.WrapText = true;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;

                        //data marker
                        cell = ws[firstRow + 3, firstCol + cnt];

                        cell.Value = curMarker;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Border.Style = Border.LineStyle.Medium;
                        cell.Style.Border.Color = Color.SystemColor.Black;
                        cell.Style.NumberFormat = numberFormat;

                        //column total
                        cell = ws[firstRow + 4, firstCol + cnt];
                        cell.Style.Font.Bold = false;
                        cell.Style.BackgroundColor = wb.Palette.GetClosestColor(217, 217, 217);
                        cell.Style.NumberFormat = numberFormat;

                        //AllTotal
                        if (parentCategory == "n/a")
                        {    //AllTotal = WBTotal + EPTotal + all the others.
                            formulaTotal += GetFormula(firstCol + cnt + 1) + (firstRow + 4) + ",";
                        }
                        cnt++;
                    }

                    //TotalIA, or TotalWB or TotalEP
                    if (parentCategory != "n/a")
                    {
                        //Add Total column
                        cell = ws[firstRow + 1, firstCol + cnt];
                        cell.Value = "Total";
                        cell.Style.Font.Bold = true;
                        cell.Style.Font.Name = "Arial";
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;

                        area = ws.CreateArea(firstRow + 1, firstCol + cnt, 2, 1);   //Merge Total
                        area.MergeCells();


                        curMarker = String.Format("%%={0}.{1}", "ComponentSource", "Total" + parentCategory);
                        cell = ws[firstRow + 3, firstCol + cnt];
                        cell.Value = curMarker;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Border.Style = Border.LineStyle.Medium;
                        cell.Style.Font.Bold = true;
                        cell.Style.NumberFormat = numberFormat;

                        //column total, set background color to gray
                        cell = ws[firstRow + 4, firstCol + cnt];
                        cell.Style.Font.Bold = true;
                        cell.Style.BackgroundColor = wb.Palette.GetClosestColor(217, 217, 217);

                        if (parentCategory == "WB" || parentCategory == "EP")
                            formulaTotal += GetFormula(firstCol + cnt + 1) + (firstRow + 4) + ",";   //put the Total columns into AllTotal

                        cnt++;
                    }

                }


            }

            //Set Style for the last column -- AllTotal
            style = wb.CreateStyle();
            style.BackgroundColor = Color.SystemColor.Black;
            style.Font.Color = Color.SystemColor.White;
            style.Font.Bold = true;
            style.Font.Name = "Arial";
            style.NumberFormat = numberFormat;
            area = ws.CreateArea(firstRow - 1, totalCol + 1, 6, 1);
            area.SetStyle(style);
            cell = ws[firstRow + 2, totalCol + 1];
            cell.Value = "All Total";
            cell.Style.Font.Bold = true;
            cell.Style.VerticalAlignment = Style.VAlign.Center;
            cell.Style.Font.Italic = true;
            cell.Style.Font.Size = 14;
            //ws[firstRow + 3, totalCol + 1].Formula = formulaTotal == "" ? "" : ("IF(COUNTA("+formulaTotal.TrimEnd(',')+")>0,SUM(" + formulaTotal.TrimEnd(',') + "),\"\")");
            ws[firstRow + 3, totalCol + 1].Formula = formulaTotal.Length == 0 ? "" : ("IF(COUNTA(" + formulaTotal.ToString().TrimEnd(',') + ")>0,SUM(" + formulaTotal.ToString().TrimEnd(',') + "),\"\")");


        }

        protected void SetUpCMSWorksheetFY2022(Workbook wb, Worksheet ws, DataSet dsCMSColumn, DataSet dsCMSColumnDesc, string reportDateTime, string strRegion, string FiscalYearandQuarter, int iTotalQuarter)
        {
            int firstCol = 1;
            int firstRow = 8;   //where Parent CMS is.
            int ColumnCount = dsCMSColumn.Tables[0].Rows.Count;
            int ColumnDesCount = dsCMSColumnDesc.Tables[0].Rows.Count;
            string formulaTotal = "";    //AllTotal = TotalWB + TotalEP + all the others(n/a) ex: sum(A2,B2,F2,E2,...)
            //get Generate Report time
            ws[0, 15].Value = reportDateTime;
            ws[4, 0].Value = strRegion;
            ws[3, 0].Value = FiscalYearandQuarter + ",Year to Quarter " + iTotalQuarter.ToString();
            ws[firstRow, firstCol - 1].Value = "State";

            //insert row for component code.
            ws.InsertRow(firstRow + 1);

            CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
            properties.CopyFormatting = true;

            Dictionary<string, Dictionary<string, string>> dic = new Dictionary<string, Dictionary<string, string>>();
            //dic.Add("IA", new Dictionary<string, string>());
            //dic.Add("WB", new Dictionary<string, string>());
            //dic.Add("CM", new Dictionary<string, string>());
            dic.Add("n/a", new Dictionary<string, string>());

            string cmso = "";   //CMSO - Other
            //string epo = "";    //EPO - Other
            for (int i = 0; i < ColumnDesCount; i++)
            {
                DataRow dr = dsCMSColumnDesc.Tables[0].Rows[i];
                //quick and dirty way to decide which parent category components belong to. 
                //if (dr[0].ToString().StartsWith("IA"))
                //    dic["IA"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString());
                //if (dr[0].ToString().StartsWith("CM"))
                //{
                    if (dr[0].ToString().Trim() == "CMSO") { cmso = dr["description"].ToString(); continue; }
                    //dic["CM"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString());
                //}
                //else if (dr[0].ToString().StartsWith("EP"))
                //{
                //    if (dr[0].ToString().Trim() == "EPO") { epo = dr["description"].ToString().Substring(13); continue; }
                //    dic["EP"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString().Substring(13));
                //}
                else
                dic["n/a"].Add(dr["lookupId"].ToString(), dr["description"].ToString());

            }
            //put Others at the end of each category.
            if (cmso.Length > 0) dic["n/a"].Add("CMSO", cmso);
            //if (epo.Length > 0) dic["EP"].Add("EPO", epo);


            int cnt = 0;    //column count on Excel
            string curMarker;
            string parentCategory;
            string cmsCode;
            Area area;
            Cell cell, cell2;
            Color backgroundcolor;
            Style style;
            string numberFormat = wb.NumberFormat.CreateNumber(0, true, true, true, false, null);   //for all numbers in #,##0 format, ex: 123,000
            ws[firstRow + 3, 0].Value = "%%=CMSSource.State";  //State Code in the first column
            //merge title row based on number of columns -- "Components" 
            ws[firstRow - 1, firstCol].Value = "Case Management Services";
            //int totalCol = dic["IA"].Keys.Count + (dic["IA"].Keys.Count > 0 ? 1 : 0) +
            //int totalCol = dic["CM"].Keys.Count + (dic["CM"].Keys.Count > 0 ? 1 : 0) +
            //            dic["EP"].Keys.Count + (dic["EP"].Keys.Count > 0 ? 1 : 0) +
                        //dic["n/a"].Keys.Count;
            int totalCol = dic["n/a"].Keys.Count;

            area = ws.CreateArea(firstRow - 1, firstCol, 1, totalCol+1);
            area.MergeCells();

            //looping through each parent category
            for (int i = 0; i < dic.Count; i++)
            {
                Dictionary<string, string> dic2 = dic[dic.Keys.ElementAt(i)];
                if (dic2.Count > 0)
                {
                    parentCategory = dic.Keys.ElementAt(i); //IA,WB,EP or n/a

                    //backgroundcolor = parentCategory == "IA" ? wb.Palette.GetClosestColor(217, 217, 217) :
                    //backgroundcolor = parentCategory == "WB" ? wb.Palette.GetClosestColor(197, 217, 241) :
                    //    parentCategory == "EP" ? wb.Palette.GetClosestColor(216, 228, 188) :
                    //    parentCategory == "n/a" ? wb.Palette.GetClosestColor(204, 192, 218) : wb.Palette.GetClosestColor(0, 0, 0);
                    backgroundcolor = parentCategory == "n/a" ? wb.Palette.GetClosestColor(217, 217, 217) : wb.Palette.GetClosestColor(0, 0, 0);

                    //increase row height of first row. 
                    RowProperties rowProperties = ws.GetRowProperties(firstRow);
                    rowProperties.Height = 60;
                    cell = ws[firstRow, firstCol + cnt];
                    //cell.Value = parentCategory == "IA" ? "Intake Action" :
                    //cell.Value = parentCategory == "WB" ? "Work-Based Learning" :
                    //     parentCategory == "EP" ? "Educational Programs" : ""; //component category header

                    cell.Style.Font.Bold = true;
                    cell.Style.Font.Italic = true;
                    cell.Style.HorizontalAlignment = Style.HAlign.Center;
                    cell.Style.VerticalAlignment = Style.VAlign.Center;
                    cell.Style.BackgroundColor = backgroundcolor;
                    cell.Style.Font.Color = Color.SystemColor.Black;
                    cell.Style.WrapText = true;

                    //if (parentCategory == "IA")
                    //{
                    //    cell.Value += "\nFor Informational Purposes Only - Not Included in \"All Total\"";
                    //    CharacterRun charrun = cell.GetCharacters(13);
                    //    charrun.Font.Color = wb.Palette.GetClosestColor(192, 0, 0);
                    //    charrun.Font.Size = 8;
                    //}

                    //merge parent category cells (also include Total column, except n/a category)
                    area = ws.CreateArea(firstRow, firstCol + cnt, 1, dic2.Count + (parentCategory == "n/a" ? 0 : 1));
                    area.MergeCells();

                    for (int j = 0; j < dic2.Count; j++)
                    {
                        cmsCode = dic2.Keys.ElementAt(j);
                        curMarker = String.Format("%%={0}.{1}", "CMSSource", cmsCode);

                        //CMS code
                        cell = ws[firstRow + 1, firstCol + cnt];

                        cell.Value = cmsCode;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.Font.Bold = true;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;
                        cell.Style.Font.Name = "Arial";
                        //description
                        cell = ws[firstRow + 2, firstCol + cnt];

                        cell.Value = dic2[cmsCode];
                        cell.Style.Font.Name = "Arial Narrow";
                        cell.Style.Font.Size = 10;
                        cell.Style.Font.Italic = true;
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.WrapText = true;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;

                        //data marker
                        cell = ws[firstRow + 3, firstCol + cnt];

                        cell.Value = curMarker;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Border.Style = Border.LineStyle.Medium;
                        cell.Style.Border.Color = Color.SystemColor.Black;
                        cell.Style.NumberFormat = numberFormat;

                        //column total
                        cell = ws[firstRow + 4, firstCol + cnt];
                        cell.Style.Font.Bold = false;
                        cell.Style.BackgroundColor = wb.Palette.GetClosestColor(217, 217, 217);
                        cell.Style.NumberFormat = numberFormat;

                        //AllTotal
                        if (parentCategory == "n/a")
                        {    //AllTotal = WBTotal + EPTotal + all the others.
                            formulaTotal += GetFormula(firstCol + cnt + 1) + (firstRow + 4) + ",";
                        }
                        cnt++;
                    }

                    //TotalIA, or TotalWB or TotalEP
                    if (parentCategory != "n/a")
                    {
                        //Add Total column
                        cell = ws[firstRow + 1, firstCol + cnt];
                        cell.Value = "Total";
                        cell.Style.Font.Bold = true;
                        cell.Style.Font.Name = "Arial";
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;

                        area = ws.CreateArea(firstRow + 1, firstCol + cnt, 2, 1);   //Merge Total
                        area.MergeCells();


                        curMarker = String.Format("%%={0}.{1}", "CMSSource", "Total" + parentCategory);
                        cell = ws[firstRow + 3, firstCol + cnt];
                        cell.Value = curMarker;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Border.Style = Border.LineStyle.Medium;

                        cell.Style.Border.Color = Color.SystemColor.Black;

                        cell.Style.Font.Bold = true;
                        cell.Style.NumberFormat = numberFormat;

                        //column total, set background color to gray
                        cell = ws[firstRow + 4, firstCol + cnt];
                        cell.Style.Font.Bold = true;
                        cell.Style.BackgroundColor = wb.Palette.GetClosestColor(217, 217, 217);

                        //if (parentCategory == "WB" || parentCategory == "EP")
                        //    formulaTotal += GetFormula(firstCol + cnt + 1) + (firstRow + 4) + ",";   //put the Total columns into AllTotal

                        cnt++;
                    }

                }


            }

            //Set Style for the last column -- AllTotal
            style = wb.CreateStyle();
            //style.BackgroundColor = Color.SystemColor.Black;
            style.BackgroundColor = wb.Palette.GetClosestColor(217, 217, 217);
            //style.Font.Color = Color.SystemColor.White;
            style.Font.Color = Color.SystemColor.Black;
            style.Font.Bold = true;
            style.Font.Name = "Arial";
            style.NumberFormat = numberFormat;
            //area = ws.CreateArea(firstRow - 1, totalCol + 1, 6, 1);
            area = ws.CreateArea(firstRow, totalCol + 1, 5, 1);
            area.SetStyle(style);
            cell = ws[firstRow + 2, totalCol + 1];
            cell.Value = "Total";
            cell.Style.Font.Bold = true;
            cell.Style.VerticalAlignment = Style.VAlign.Center;
            cell.Style.HorizontalAlignment = Style.HAlign.Center;
            cell.Style.Font.Italic = true;
            cell.Style.Font.Size = 14;

            
            //ws[firstRow + 3, totalCol + 1].Formula = formulaTotal == "" ? "" : ("IF(COUNTA("+formulaTotal.TrimEnd(',')+")>0,SUM(" + formulaTotal.TrimEnd(',') + "),\"\")");
            ws[firstRow + 3, totalCol + 1].Formula = formulaTotal.Length == 0 ? "" : ("IF(COUNTA(" + formulaTotal.ToString().TrimEnd(',') + ")>0,SUM(" + formulaTotal.ToString().TrimEnd(',') + "),\"\")");
            cell = ws[firstRow + 3, totalCol + 1];
            cell.Style.Border.Style = Border.LineStyle.Medium;
            cell.Style.Border.Color = Color.SystemColor.Black;


        }
        //CR 2373 - the new form version of 583 changed format of report
        //reuse existing template with modifications. ex: change background colors.
        protected void SetUpComponentWorksheetFY2018(Workbook wb, Worksheet ws, DataSet dsComponentColumn, DataSet dsComponentColumnDesc, string reportDateTime, string strRegion, string FiscalYearandQuarter, int iTotalQuarter)
        {
            int firstCol = 1;
            int firstRow = 8;   //where Parent component category is.
            int ColumnCount = dsComponentColumn.Tables[0].Rows.Count;
            int ColumnDesCount = dsComponentColumnDesc.Tables[0].Rows.Count;
            string formulaTotal="";    //AllTotal = TotalWB + TotalEP + all the others(n/a) ex: sum(A2,B2,F2,E2,...)
            //get Generate Report time
            ws[0, 15].Value = reportDateTime;
            ws[4, 0].Value = strRegion;
            ws[3, 0].Value = FiscalYearandQuarter + ",Year to Quarter " + iTotalQuarter.ToString();
            ws[firstRow, firstCol - 1].Value = "State";

            //insert row for component code.
            ws.InsertRow(firstRow + 1);

            CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
            properties.CopyFormatting = true;

            Dictionary<string, Dictionary<string, string>> dic = new Dictionary<string, Dictionary<string, string>>();
            dic.Add("IA", new Dictionary<string, string>());
            dic.Add("WB", new Dictionary<string, string>());
            dic.Add("EP", new Dictionary<string, string>());
            dic.Add("n/a", new Dictionary<string, string>());

            string wblo = "";   //WB - Other
            string epo = "";    //EPO - Other
            for (int i = 0; i < ColumnDesCount; i++)
            {
                DataRow dr = dsComponentColumnDesc.Tables[0].Rows[i];
                //quick and dirty way to decide which parent category components belong to. 
                if (dr[0].ToString().StartsWith("IA"))
                    dic["IA"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString());
                else if (dr[0].ToString().StartsWith("WB"))
                {
                    if (dr[0].ToString().Trim() == "WBLO") { wblo = dr["description"].ToString(); continue; }
                    dic["WB"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString());
                }
                else if (dr[0].ToString().StartsWith("EP"))
                {
                    if (dr[0].ToString().Trim() == "EPO") { epo = dr["description"].ToString(); continue; }
                    dic["EP"].Add(dr["lookupId"].ToString().Trim(), dr["description"].ToString());
                }
                else
                    dic["n/a"].Add(dr["lookupId"].ToString(), dr["description"].ToString());
                
            }
            //put Others at the end of each category.
            if(wblo.Length>0) dic["WB"].Add("WBLO", wblo);
            if(epo.Length> 0) dic["EP"].Add("EPO", epo);


            int cnt = 0;    //column count on Excel
            string curMarker;
            string parentCategory;
            string componentCode;
            Area area;
            Cell cell;
            Color backgroundcolor;
            Style style;
            string numberFormat = wb.NumberFormat.CreateNumber(0, true, true, true, false, null);   //for all numbers in #,##0 format, ex: 123,000
            ws[firstRow+3, 0].Value = "%%=ComponentSource.State";  //State Code in the first column
            //merge title row based on number of columns -- "Components" 
            ws[firstRow-1, firstCol].Value = "Components";
            int totalCol = dic["IA"].Keys.Count + (dic["IA"].Keys.Count > 0 ? 1 : 0) +
                        dic["WB"].Keys.Count + (dic["WB"].Keys.Count > 0 ? 1 : 0) +
                        dic["EP"].Keys.Count + (dic["EP"].Keys.Count > 0 ? 1 : 0) +
                        dic["n/a"].Keys.Count;

            area = ws.CreateArea(firstRow - 1, firstCol, 1, totalCol);
            area.MergeCells();

            //looping through each parent category
            for (int i=0;i<dic.Count;i++)
            {
                Dictionary<string, string> dic2 = dic[dic.Keys.ElementAt(i)];
                if (dic2.Count > 0) {
                    parentCategory = dic.Keys.ElementAt(i); //IA,WB,EP or n/a

                    backgroundcolor = parentCategory == "IA" ? wb.Palette.GetClosestColor(217, 217, 217) :
                        parentCategory == "WB" ? wb.Palette.GetClosestColor(197, 217, 241) :
                        parentCategory == "EP" ? wb.Palette.GetClosestColor(216, 228, 188) :
                        parentCategory == "n/a" ? wb.Palette.GetClosestColor(204, 192, 218) : wb.Palette.GetClosestColor(0, 0, 0);

                    //increase row height of first row. 
                    RowProperties rowProperties = ws.GetRowProperties(firstRow);
                    rowProperties.Height = 60;
                    cell = ws[firstRow, firstCol + cnt];
                    cell.Value = parentCategory == "IA" ? "Intake Action" :
                        parentCategory == "WB" ? "Work-Based Learning" :
                        parentCategory == "EP" ? "Educational Programs" : ""; //component category header

                    cell.Style.Font.Bold = true;
                    cell.Style.Font.Italic = true;
                    cell.Style.HorizontalAlignment = Style.HAlign.Center;
                    cell.Style.VerticalAlignment = Style.VAlign.Center;
                    cell.Style.BackgroundColor = backgroundcolor;
                    cell.Style.Font.Color = Color.SystemColor.Black;
                    cell.Style.WrapText = true;
                    
                    if (parentCategory == "IA")
                    {
                        cell.Value += "\nFor Informational Purposes Only - Not Included in \"All Total\"";
                        CharacterRun charrun = cell.GetCharacters(13);
                        charrun.Font.Color = wb.Palette.GetClosestColor(192, 0, 0);
                        charrun.Font.Size = 8;
                    }

                    //merge parent category cells (also include Total column, except n/a category)
                    area = ws.CreateArea(firstRow, firstCol + cnt, 1, dic2.Count + (parentCategory == "n/a" ? 0 : 1));
                    area.MergeCells();

                    for (int j = 0; j < dic2.Count; j++) {
                        componentCode = dic2.Keys.ElementAt(j);
                        curMarker = String.Format("%%={0}.{1}", "ComponentSource", componentCode);
                        
                        //component code
                        cell = ws[firstRow + 1, firstCol + cnt];

                        cell.Value = componentCode;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.Font.Bold = true;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;
                        cell.Style.Font.Name = "Arial";
                        //description
                        cell = ws[firstRow + 2, firstCol + cnt];
                        
                        cell.Value = dic2[componentCode];
                        cell.Style.Font.Name = "Arial Narrow";
                        cell.Style.Font.Size = 10;
                        cell.Style.Font.Italic = true;
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.WrapText = true;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;
                        
                        //data marker
                        cell = ws[firstRow + 3, firstCol + cnt];

                        cell.Value = curMarker;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Border.Style = Border.LineStyle.Medium;
                        cell.Style.Border.Color = Color.SystemColor.Black;
                        cell.Style.NumberFormat = numberFormat;

                        //column total
                        cell = ws[firstRow + 4, firstCol + cnt];
                        cell.Style.Font.Bold = false;
                        cell.Style.BackgroundColor = wb.Palette.GetClosestColor(217, 217, 217);
                        cell.Style.NumberFormat = numberFormat;

                        //AllTotal
                        if (parentCategory == "n/a")
                        {    //AllTotal = WBTotal + EPTotal + all the others.
                            formulaTotal += GetFormula(firstCol + cnt + 1) + (firstRow + 4) + ",";                           
                        }
                        cnt++;
                    }

                    //TotalIA, or TotalWB or TotalEP
                    if (parentCategory != "n/a")
                    {
                        //Add Total column
                        cell = ws[firstRow + 1, firstCol + cnt];
                        cell.Value = "Total";
                        cell.Style.Font.Bold = true;
                        cell.Style.Font.Name = "Arial";
                        cell.Style.VerticalAlignment = Style.VAlign.Center;
                        cell.Style.HorizontalAlignment = Style.HAlign.Center;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Font.Color = Color.SystemColor.Black;

                        area = ws.CreateArea(firstRow + 1, firstCol + cnt, 2, 1);   //Merge Total
                        area.MergeCells();


                        curMarker = String.Format("%%={0}.{1}", "ComponentSource", "Total" + parentCategory);
                        cell = ws[firstRow + 3, firstCol + cnt];
                        cell.Value = curMarker;
                        cell.Style.BackgroundColor = backgroundcolor;
                        cell.Style.Border.Style = Border.LineStyle.Medium;
                        cell.Style.Font.Bold = true;
                        cell.Style.NumberFormat = numberFormat;

                        //column total, set background color to gray
                        cell = ws[firstRow + 4, firstCol + cnt];
                        cell.Style.Font.Bold = true;
                        cell.Style.BackgroundColor = wb.Palette.GetClosestColor(217, 217, 217);

                        if (parentCategory == "WB" || parentCategory == "EP")
                            formulaTotal += GetFormula(firstCol + cnt + 1)+(firstRow + 4) + ",";   //put the Total columns into AllTotal
                            
                        cnt++;
                    }
                    
                }
                

            }

            //Set Style for the last column -- AllTotal
            style = wb.CreateStyle();
            style.BackgroundColor = Color.SystemColor.Black;
            style.Font.Color = Color.SystemColor.White;
            style.Font.Bold = true;
            style.Font.Name = "Arial";
            style.NumberFormat = numberFormat; 
            area = ws.CreateArea(firstRow - 1, totalCol + 1, 6, 1);
            area.SetStyle(style);
            cell = ws[firstRow + 2, totalCol + 1];
            cell.Value = "All Total";
            cell.Style.Font.Bold = true;
            cell.Style.VerticalAlignment = Style.VAlign.Center;
            cell.Style.Font.Italic = true;
            cell.Style.Font.Size = 14;
            //ws[firstRow + 3, totalCol + 1].Formula = formulaTotal == "" ? "" : ("IF(COUNTA("+formulaTotal.TrimEnd(',')+")>0,SUM(" + formulaTotal.TrimEnd(',') + "),\"\")");
            ws[firstRow + 3, totalCol + 1].Formula = formulaTotal.Length == 0 ? "" : ("IF(COUNTA(" + formulaTotal.ToString().TrimEnd(',') + ")>0,SUM(" + formulaTotal.ToString().TrimEnd(',') + "),\"\")");

           
        }

        protected void SetUpComponentWorksheet(Workbook wb, Worksheet ws, DataSet dsComponentColumn, DataSet dsComponentColumnDesc, string reportDateTime, string strRegion, string FiscalYearandQuarter, int iTotalQuarter)
         {
             int firstCol = 0;
             int firstRow = 8;
             int ColumnCount = dsComponentColumn.Tables[0].Rows.Count;
             int ColumnDesCount = dsComponentColumnDesc.Tables[0].Rows.Count;
             //get Generate Report time
             ws[0, 15].Value = reportDateTime;
             ws[4, 0].Value = strRegion;
             ws[3, 0].Value = FiscalYearandQuarter + ",Year to Quarter " + iTotalQuarter.ToString();
             

             CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
             properties.CopyFormatting = true;

             //Component Name format
             Area ar = ws.CreateArea(firstRow, 1, 1, 1);
            
             //for Component Description format
             Area ar1 = ws.CreateArea(firstRow + 1, 1, 1, 1);
          
            //for Total format 
             Area ar2 = ws.CreateArea(firstRow + 3, 1, 1, 1);
           
            //for State Data format 
             Area ar5 = ws.CreateArea(firstRow + 2, 1, 1, 1);

           

                 for (int i = 0; i < ColumnCount; i++)
                 {


                     string curMarker = String.Format("%%={0}.{1}", "ComponentSource", dsComponentColumn.Tables[0].Rows[i][0].ToString().Trim());
                     //Write (fieldname) on the first row to mark as headers

                     if (i > 1)
                     {
                         ws.CopyPaste(firstRow, firstCol + i, ar, properties);
                         ws.CopyPaste(firstRow + 2, firstCol + i, ar5, properties);
                         ws.CopyPaste(firstRow + 3, firstCol + i, ar2, properties);

                     }
                     ws[firstRow, firstCol + i].Value = curMarker + "(fieldname)";
                     ws[firstRow, firstCol + i].Style.Font.Bold = true;


                     ws[firstRow + 2, firstCol + i].Value = curMarker;

                     if (i > 0)
                     {
                         ws.CopyPaste(firstRow + 1, i, ar1, properties);                       
                         ws[firstRow + 1, firstCol + i].Value = dsComponentColumnDesc.Tables[0].Rows[i - 1][1].ToString();
                         //Get "Total" in template Line 12
                          ws[firstRow + 3, firstCol + i].Formula = "=If(CountA(" + GetFormula(i + 1) + (firstRow + 3).ToString() + ":" + GetFormula(i + 1) + (firstRow + 3).ToString() + ")>0" + ",Sum(" + GetFormula(i + 1) + (firstRow + 3).ToString() + ":" + GetFormula(i + 1) + (firstRow + 3).ToString() + ")," + "\"\")";

                     }

                 }


                 //Get Component Description in Row 10
                 Area ar3 = ws.CreateArea(firstRow - 1, firstCol + 1, 1, ColumnDesCount);
                 ws[firstRow - 1, 1].Value = "Component";
                 ar3.MergeCells();

                 //Get Total Description 
                 ws.CopyPaste(firstRow - 1, firstCol + ColumnCount, ar2, properties);
                 Area ar4 = ws.CreateArea(firstRow - 1, firstCol + ColumnCount, 3, 1);
                 ws[firstRow, firstCol + ColumnCount].Value = "Total";
                 ar4.MergeCells();
                 ws[firstRow, firstCol + ColumnCount].Style.Font.Size = 14;
                 ws[firstRow, firstCol + ColumnCount].Style.Font.Italic = true;

                 //Get "Total" in template Line 12
                 ws.CopyPaste(firstRow + 2, firstCol + ColumnCount, ar2, properties);
                 string Formula1 = "=if(CountA(B" + (firstRow + 3).ToString() + ":" + GetFormula(ColumnCount) + (firstRow + 3).ToString() + ")>0" + ",SUM(B" + (firstRow + 3).ToString() + ":" + GetFormula(ColumnCount) + (firstRow + 3).ToString() + ")," + "\"\")";
                 ws[firstRow + 2, firstCol + ColumnCount].Formula = Formula1;

                 ws.CopyPaste(firstRow + 3, firstCol + ColumnCount, ar2, properties);
                 ws[firstRow + 3, firstCol + ColumnCount].Formula = "=if(CountA(" + GetFormula(ColumnCount + 1) + (firstRow + 3).ToString() + ":" + GetFormula(ColumnCount + 1) + (firstRow + 3).ToString() + ")>0" + ",Sum(" + GetFormula(ColumnCount + 1) + (firstRow + 3).ToString() + ":" + GetFormula(ColumnCount + 1) + (firstRow + 3).ToString() + ")," + "\"\")";
             
                     
         }
         protected string GetFormula(int Index)
         {
             String[] LetterMapping = { "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE" };
             String Letter = string.Empty;
             if (Index / 31 == 0)
             {
                 Letter = LetterMapping[Index % 31 - 1];
             }
             else
             {
                 Letter = LetterMapping[Index / 31 - 1] + LetterMapping[Index % 31 - 1];
             }
             return Letter;
         }

        /*
         * Get Dynamic component column description including "State"
         */ 
         protected DataSet GetComponentColumn(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
         {
             StringBuilder strBuild = new StringBuilder();
             strBuild.Append(@"select ' State' as lookupid 
                               Union
                               select distinct lookupid 
                                from TSubmissionDatarow583 TSD 
                                inner join TSubmission583 TSM
                                on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                   and TSM.StatusId='p'
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$ order by Lookupid"
                                );
             strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
             strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
             if (Loc.Length == 0)
             {

                 strBuild.Replace("$LOC$", Loc);
             }
             else
             {
                 strBuild.Replace("$LOC$", " And " + Loc);
             }
             return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString , CommandType.Text, strBuild.ToString());
         }


        protected DataSet GetCMSColumn(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
        {
            StringBuilder strBuild = new StringBuilder();
            strBuild.Append(@"select ' State' as lookupid 
                               Union
                               select distinct lookupid 
                                from TSubmissionDatarow583 TSD 
                                inner join TSubmission583 TSM
                                on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                   and TSM.StatusId='p'
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$ order by Lookupid"
                               );
            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            if (Loc.Length == 0)
            {

                strBuild.Replace("$LOC$", Loc);
            }
            else
            {
                strBuild.Replace("$LOC$", " And " + Loc);
            }
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
        }

        /*
         * Get the CutOff Time for Submission Database 
         */
        protected int GetReportCutOffTime()
         {
             string sql = @" SELECT CYMonthEnd FROM TNdbDatabase WHERE NdbDatabaseId ='SUBMISSION'";
             int CutoffTime = Convert.ToInt32(SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql));
             return CutoffTime;
         }

         protected String GetRegionName(string Loc)
         {
             string sqlRegion = @"select Shortname from TRegion where RegionId=" + Loc;
             return SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sqlRegion).ToString();

         }
        /*
         * Get Dynamical Component value set corresponding to component column 
         */
         protected DataSet GetDynamicalComponentSet(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
         {
             StringBuilder strBuild = new StringBuilder();
             strBuild.Append(@"DECLARE @cols AS NVARCHAR(MAX), @query  AS NVARCHAR(MAX);
		 
		 select @Cols= STUFF((SELECT  
           ',' + QUOTENAME(replace(lookupid, '-', ''))
               FROM TSubmissionDatarow583 TSD
			     inner join TSubmission583 TSM
                 on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                   and TSM.StatusId='p'
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$
			                        group by lookupid
                                ORDER BY lookupid
               FOR XML PATH(''), TYPE
               ).value('.', 'NVARCHAR(MAX)') 
               ,1,1,'')
------ CR 2373 --------------------
declare @TotalIA nvarchar(max), @TotalWB nvarchar(max), @TotalEP nvarchar(max), @TotalClause nvarchar(max);

select 
	   -- if none of these components appears, Total will be a NULL string and won't appear in select clause.
	  @TotalIA = stuff(
		case when CharIndex('[IAO]',@Cols) > 0 then '+isnull([IAO],0)' else '' end +
		case when CharIndex('[IAA]',@Cols) > 0 then '+isnull([IAA],0)' else '' end , 1, 1, ''),

	  @TotalWB = stuff(
		case when CharIndex('[WBLOJT]',@Cols) > 0 then '+isnull([WBLOJT],0)' else '' end +
		case when CharIndex('[WBLPA]',@Cols) > 0 then '+isnull([WBLPA],0)' else '' end +
		case when CharIndex('[WBLI]',@Cols) > 0 then '+isnull([WBLI],0)' else '' end +
		case when CharIndex('[WBLSE]',@Cols) > 0 then '+isnull([WBLSE],0)' else '' end +

        case when CharIndex('[WBLA]',@Cols) > 0 then '+isnull([WBLA],0)' else '' end +
		case when CharIndex('[WBLASUB]',@Cols) > 0 then '+isnull([WBLASUB],0)' else '' end +
		case when CharIndex('[WBLISUB]',@Cols) > 0 then '+isnull([WBLISUB],0)' else '' end +
		case when CharIndex('[WBLOSUB]',@Cols) > 0 then '+isnull([WBLOSUB],0)' else '' end +
		case when CharIndex('[WBLPASUB]',@Cols) > 0 then '+isnull([WBLPASUB],0)' else '' end +
		case when CharIndex('[WBLTJ]',@Cols) > 0 then '+isnull([WBLTJ],0)' else '' end +
		case when CharIndex('[WBLTJSUB]',@Cols) > 0 then '+isnull([WBLTJSUB],0)' else '' end +

		case when CharIndex('[WBLO]',@Cols) > 0 then '+isnull([WBLO],0)' else '' end , 1, 1, ''),

	  @TotalEP = stuff(
		case when CharIndex('[EPB]',@Cols) > 0 then '+isnull([EPB],0)' else '' end +
		case when CharIndex('[EPC]',@Cols) > 0 then '+isnull([EPC],0)' else '' end +
		case when CharIndex('[EPEL]',@Cols) > 0 then '+isnull([EPEL],0)' else '' end +
		case when CharIndex('[EPIE]',@Cols) > 0 then '+isnull([EPIE],0)' else '' end +
		case when CharIndex('[EPWRT]',@Cols) > 0 then '+isnull([EPWRT],0)' else '' end +
		case when CharIndex('[EPO]',@Cols) > 0 then '+isnull([EPO],0)' else '' end, 1, 1, '')


select @TotalClause =   case when @TotalIA is null then '' else 'nullif((' + @TotalIA + '),0) as TotalIA,' end +
						case when @TotalWB is null then '' else 'nullif((' + @TotalWB + '),0) as TotalWB,' end +
						case when @TotalEP is null then '' else 'nullif((' + @TotalEP + '),0) as TotalEP,' end

-- @TotalClause example: (isnull([IAO],0)) as TotalIA,(isnull([WBLOJT],0)+isnull([WBLO],0)) as TotalWB,(isnull([EPB],0)+isnull([EPC],0)+isnull([EPEL],0)+isnull([EPIE],0)+isnull([EPWRT],0)+isnull([EPO],0)) as TotalEP,
-- Add @TotalClause to below select query (only one place)
-----------------------------------

	  select @Query='select distinct TSN.name as State,' +@TotalClause +@cols+' 
					from 
					(select TS.name 
					from TAgency_program_formWhen  TAPF
					inner join TAgency  TA 
					on TAPF.AgencyId=TA.AgencyID 
					inner join TState TS
					on TS.Stateid=TA.StateId  $LOC$  
					where TAPF.ProgramId=''SNAP-OP'' and TAPF.formid=''583'' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)
					) TSN 
 
					left join       
	                 
				   (Select Name,'+ @Cols + '
				   from 
				           (select  TS.Name, replace(lookupid, ''-'', '''') lookupid, Sum(cellvalue) cellvalue
				           from 
			              (select SubmissionID,
						   lookupID, Sum(cellvalue) as cellvalue
                                        from TSubmissionDataRow583 TSDR
                                        where SubmissionId in 
                                        (
                                        select TSFA.SubmissionID
                                        from 
                                            ( select SubmissionID, ForCyMonth,AgencyID,
	                                        case 
	                                        when SUBMISSIONTYPEID = ''Close'' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                        else (ONCYMONTH*10 + REVISION) end as weight
	                                        from TSubmission583
		                                        where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$  and StatusID=''P'' 
                                        )  TSFA
                                        inner join
                                        (
                                                select  AgencyID, MAX(weight) as weight
                                                from 
                                                (
                                                select SubmissionID,forcymonth, AgencyID,
                                                case 
                                                    when SUBMISSIONTYPEID = ''Close'' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                    else (ONCYMONTH*10 + REVISION) end as weight
                                                from TSubmission583
                                                where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and StatusID=''P''
                                                ) as A
                                                    group by AgencyID
                                           ) as B
                                                    on TSFA.AgencyId=B.AgencyId and TSFA.weight=B.weight and TSFA.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
							)
							 and  Substring(FormcellId,12,LEN(formcellid)-11)=''6C.1''
							 group by SubmissionId, Lookupid
							 ) A 
							 inner join TSubmission583 TSM
							on TSM.SubmissionId=A.SubmissionId 
							inner join TAgency TA 
							on TSM.AgencyId=TA.Agencyid
							inner join TState TS 
							on TS.StateId=TA.StateID  $LOC$ 
							group by TS.Name,lookupid
							 ) AS SourceTable 
							PIVOT
                               (min(cellvalue) for lookupid In (' + @Cols+')) AS PivotTable ) as Temp on Temp.name=TSN.name 
                               order by TSN.name'
					execute(@query)");


             strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
             strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
             if (Loc.Length == 0)
             {

                 strBuild.Replace("$LOC$", Loc);
             }
             else
             {
                 strBuild.Replace("$LOC$", " And " + Loc);
             }
             return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
         }

        protected DataSet GetDynamicalCMSSet(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
        {
            StringBuilder strBuild = new StringBuilder();
            strBuild.Append(@"DECLARE @cols AS NVARCHAR(MAX), @query  AS NVARCHAR(MAX);
		 
		 select @Cols= STUFF((SELECT  
           ',' + QUOTENAME(lookupid)
               FROM TSubmissionDatarow583 TSD
			     inner join TSubmission583 TSM
                 on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                   and TSM.StatusId='p'
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$
			                        group by lookupid
                                ORDER BY lookupid
               FOR XML PATH(''), TYPE
               ).value('.', 'NVARCHAR(MAX)') 
               ,1,1,'')
------ CR 2373 --------------------
declare @TotalIA nvarchar(max), @TotalWB nvarchar(max), @TotalEP nvarchar(max), @TotalClause nvarchar(max);

select 
	   -- if none of these components appears, Total will be a NULL string and won't appear in select clause.
	  @TotalIA = stuff(
		case when CharIndex('[IAO]',@Cols) > 0 then '+isnull([IAO],0)' else '' end +
		case when CharIndex('[IAA]',@Cols) > 0 then '+isnull([IAA],0)' else '' end , 1, 1, ''),

	  @TotalWB = stuff(
		case when CharIndex('[WBLOJT]',@Cols) > 0 then '+isnull([WBLOJT],0)' else '' end +
		case when CharIndex('[WBLPA]',@Cols) > 0 then '+isnull([WBLPA],0)' else '' end +
		case when CharIndex('[WBLI]',@Cols) > 0 then '+isnull([WBLI],0)' else '' end +
		case when CharIndex('[WBLSE]',@Cols) > 0 then '+isnull([WBLSE],0)' else '' end +
		case when CharIndex('[WBLO]',@Cols) > 0 then '+isnull([WBLO],0)' else '' end , 1, 1, ''),

	  @TotalEP = stuff(
		case when CharIndex('[EPB]',@Cols) > 0 then '+isnull([EPB],0)' else '' end +
		case when CharIndex('[EPC]',@Cols) > 0 then '+isnull([EPC],0)' else '' end +
		case when CharIndex('[EPEL]',@Cols) > 0 then '+isnull([EPEL],0)' else '' end +
		case when CharIndex('[EPIE]',@Cols) > 0 then '+isnull([EPIE],0)' else '' end +
		case when CharIndex('[EPWRT]',@Cols) > 0 then '+isnull([EPWRT],0)' else '' end +
		case when CharIndex('[EPO]',@Cols) > 0 then '+isnull([EPO],0)' else '' end, 1, 1, '')


select @TotalClause =   case when @TotalIA is null then '' else 'nullif((' + @TotalIA + '),0) as TotalIA,' end +
						case when @TotalWB is null then '' else 'nullif((' + @TotalWB + '),0) as TotalWB,' end +
						case when @TotalEP is null then '' else 'nullif((' + @TotalEP + '),0) as TotalEP,' end

-- @TotalClause example: (isnull([IAO],0)) as TotalIA,(isnull([WBLOJT],0)+isnull([WBLO],0)) as TotalWB,(isnull([EPB],0)+isnull([EPC],0)+isnull([EPEL],0)+isnull([EPIE],0)+isnull([EPWRT],0)+isnull([EPO],0)) as TotalEP,
-- Add @TotalClause to below select query (only one place)
-----------------------------------

	  select @Query='select distinct TSN.name as State,' +@TotalClause +@cols+' 
					from 
					(select TS.name 
					from TAgency_program_formWhen  TAPF
					inner join TAgency  TA 
					on TAPF.AgencyId=TA.AgencyID 
					inner join TState TS
					on TS.Stateid=TA.StateId  $LOC$  
					where TAPF.ProgramId=''SNAP-OP'' and TAPF.formid=''583'' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)
					) TSN 
 
					left join       
	                 
				   (Select Name,'+ @Cols + '
				   from 
				           (select  TS.Name, lookupid, Sum(cellvalue) cellvalue
				           from 
			              (select SubmissionID,
						   lookupID, Sum(cellvalue) as cellvalue
                                        from TSubmissionDataRow583 TSDR
                                        where SubmissionId in 
                                        (
                                        select TSFA.SubmissionID
                                        from 
                                            ( select SubmissionID, ForCyMonth,AgencyID,
	                                        case 
	                                        when SUBMISSIONTYPEID = ''Close'' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                        else (ONCYMONTH*10 + REVISION) end as weight
	                                        from TSubmission583
		                                        where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$  and StatusID=''P'' 
                                        )  TSFA
                                        inner join
                                        (
                                                select  AgencyID, MAX(weight) as weight
                                                from 
                                                (
                                                select SubmissionID,forcymonth, AgencyID,
                                                case 
                                                    when SUBMISSIONTYPEID = ''Close'' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                    else (ONCYMONTH*10 + REVISION) end as weight
                                                from TSubmission583
                                                where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and StatusID=''P''
                                                ) as A
                                                    group by AgencyID
                                           ) as B
                                                    on TSFA.AgencyId=B.AgencyId and TSFA.weight=B.weight and TSFA.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
							)
							 and  Substring(FormcellId,12,LEN(formcellid)-11)=''6XC.1''
							 group by SubmissionId, Lookupid
							 ) A 
							 inner join TSubmission583 TSM
							on TSM.SubmissionId=A.SubmissionId 
							inner join TAgency TA 
							on TSM.AgencyId=TA.Agencyid
							inner join TState TS 
							on TS.StateId=TA.StateID  $LOC$ 
							group by TS.Name,lookupid
							 ) AS SourceTable 
							PIVOT
                               (min(cellvalue) for lookupid In (' + @Cols+')) AS PivotTable ) as Temp on Temp.name=TSN.name 
                               order by TSN.name'
					execute(@query)");


            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            if (Loc.Length == 0)
            {

                strBuild.Replace("$LOC$", Loc);
            }
            else
            {
                strBuild.Replace("$LOC$", " And " + Loc);
            }
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
        }

        protected DataSet GetDynamicalOtherSet(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
        {
            StringBuilder strBuild = new StringBuilder();
            strBuild.Append(@"DECLARE @cols AS NVARCHAR(MAX), @query  AS NVARCHAR(MAX);
		 
		 select @Cols= STUFF((SELECT  
           ',' + QUOTENAME(replace(lookupid, '-', ''))
               FROM TSubmissionDatarow583 TSD
			     inner join TSubmission583 TSM
                 on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                   and TSM.StatusId='p' AND TSD.LookupId IN ('CMSO', 'EPO', 'WBLO', 'WBLO-SUB')
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$
			                        group by lookupid
                                ORDER BY lookupid
               FOR XML PATH(''), TYPE
               ).value('.', 'NVARCHAR(MAX)') 
               ,1,1,'')

	  select @Query='select distinct TSN.name as State,' +@cols+' 
					from 
					(select TS.name 
					from TAgency_program_formWhen  TAPF
					inner join TAgency  TA 
					on TAPF.AgencyId=TA.AgencyID 
					inner join TState TS
					on TS.Stateid=TA.StateId  $LOC$  
					where TAPF.ProgramId=''SNAP-OP'' and TAPF.formid=''583'' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)
					) TSN 
 
					left join       
	                 
				   (Select Name,'+ @Cols + '
				   from 
				           (select  TS.Name, replace(lookupid, ''-'', '''') lookupid, cellvalue
				           from 
			              (select SubmissionID,
						   lookupID, STRING_AGG(cellvalue, ''; '') cellvalue
                                        from TSubmissionDataTextRow583 TSDR
                                        where SubmissionId in 
                                        (
                                        select TSFA.SubmissionID
                                        from 
                                            ( select SubmissionID, ForCyMonth,AgencyID,
	                                        case 
	                                        when SUBMISSIONTYPEID = ''Close'' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                        else (ONCYMONTH*10 + REVISION) end as weight
	                                        from TSubmission583
		                                        where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$  and StatusID=''P'' 
                                        )  TSFA
                                        inner join
                                        (
                                                select  AgencyID, MAX(weight) as weight
                                                from 
                                                (
                                                select SubmissionID,forcymonth, AgencyID,
                                                case 
                                                    when SUBMISSIONTYPEID = ''Close'' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                    else (ONCYMONTH*10 + REVISION) end as weight
                                                from TSubmission583
                                                where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and StatusID=''P''
                                                ) as A
                                                    group by AgencyID
                                           ) as B
                                                    on TSFA.AgencyId=B.AgencyId and TSFA.weight=B.weight and TSFA.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
							)
							 
							 group by SubmissionId, Lookupid
							 ) A 
							 inner join TSubmission583 TSM
							on TSM.SubmissionId=A.SubmissionId 
							inner join TAgency TA 
							on TSM.AgencyId=TA.Agencyid
							inner join TState TS 
							on TS.StateId=TA.StateID  $LOC$ 
							
							 ) AS SourceTable 
							PIVOT
                               (min(cellvalue) for lookupid In (' + @Cols+')) AS PivotTable ) as Temp on Temp.name=TSN.name 
                               order by TSN.name'
					execute(@query)");


            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            if (Loc.Length == 0)
            {

                strBuild.Replace("$LOC$", Loc);
            }
            else
            {
                strBuild.Replace("$LOC$", " And " + Loc);
            }
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
        }


        /*
         * Get Dynamical Component description corresponding to component column 
         */
        protected DataSet GetComponentDescription(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
         {
             StringBuilder strBuild = new StringBuilder();
            //strBuild.Append(@" select lookupid, description 
            //                   from FPRS..TLookup
            //                   where lookupid in 
            //                   (
            //                   select distinct lookupid 
            //                   from TSubmissionDatarow583 TSD 
            //                   inner join TSubmission583 TSM
            //                   on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
            //                       and TSM.StatusId='p'
            //                   inner join TAgency TA 
            //                   on TSM.AgencyId=TA.Agencyid
            //                   inner join TState TS 
            //                   on TS.StateId=TA.StateID $LOC$
            //                   ) and ($BeginForCYMonth$ between CYMonthStart and CYMonthEnd or $EndForCYMonth$ between CYMonthStart and CYMonthEnd)
            //                   order by Lookupid

            //               ");

            strBuild.Append(@" select lookupid, description 
                                from D2I..TLookup
                                where LookupTypeId='etc' and lookupid in 
                                (
                                select distinct lookupid 
                                from TSubmissionDatarow583 TSD 
                                inner join TSubmission583 TSM
                                on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                    and TSM.StatusId='p'
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$
                                ) and ($BeginForCYMonth$ between CYMonthStart and CYMonthEnd or $EndForCYMonth$ between CYMonthStart and CYMonthEnd)
                                order by Lookupid
                              
                            ");
            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
             strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
             if (Loc.Length == 0)
             {

                 strBuild.Replace("$LOC$", Loc);
             }
             else
             {
                 strBuild.Replace("$LOC$", " And " + Loc);
             }
             return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
         }

        protected DataSet GetCMSDescription(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
        {
            StringBuilder strBuild = new StringBuilder();
            //strBuild.Append(@" select lookupid, description 
            //                   from FPRS..TLookup
            //                   where lookupid in 
            //                   (
            //                   select distinct lookupid 
            //                   from TSubmissionDatarow583 TSD 
            //                   inner join TSubmission583 TSM
            //                   on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
            //                       and TSM.StatusId='p'
            //                   inner join TAgency TA 
            //                   on TSM.AgencyId=TA.Agencyid
            //                   inner join TState TS 
            //                   on TS.StateId=TA.StateID $LOC$
            //                   ) and ($BeginForCYMonth$ between CYMonthStart and CYMonthEnd or $EndForCYMonth$ between CYMonthStart and CYMonthEnd)
            //                   order by Lookupid

            //               ");

            strBuild.Append(@" select lookupid, description 
                                from D2I..TLookup
                                where LookupTypeId='etc1' and lookupid in 
                                (
                                select distinct lookupid 
                                from TSubmissionDatarow583 TSD 
                                inner join TSubmission583 TSM
                                on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                    and TSM.StatusId='p'
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$
                                ) and ($BeginForCYMonth$ between CYMonthStart and CYMonthEnd or $EndForCYMonth$ between CYMonthStart and CYMonthEnd)
                                order by Lookupid
                              
                            ");
            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            if (Loc.Length == 0)
            {

                strBuild.Replace("$LOC$", Loc);
            }
            else
            {
                strBuild.Replace("$LOC$", " And " + Loc);
            }
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
        }

        protected DataSet GetOtherD(int iBeginForCYMonth, int iEndForCYMonth, string Loc)
        {
            StringBuilder strBuild = new StringBuilder();
            //strBuild.Append(@" select lookupid, description 
            //                   from FPRS..TLookup
            //                   where lookupid in 
            //                   (
            //                   select distinct lookupid 
            //                   from TSubmissionDatarow583 TSD 
            //                   inner join TSubmission583 TSM
            //                   on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
            //                       and TSM.StatusId='p'
            //                   inner join TAgency TA 
            //                   on TSM.AgencyId=TA.Agencyid
            //                   inner join TState TS 
            //                   on TS.StateId=TA.StateID $LOC$
            //                   ) and ($BeginForCYMonth$ between CYMonthStart and CYMonthEnd or $EndForCYMonth$ between CYMonthStart and CYMonthEnd)
            //                   order by Lookupid

            //               ");

            strBuild.Append(@" select lookupid
                                from D2I..TLookup
                                where LookupTypeId in ('etc', 'etc1') and lookupid in 
                                (
                                select distinct lookupid 
                                from TSubmissionDatarow583 TSD 
                                inner join TSubmission583 TSM
                                on TSD.SubmissionId=TSM.SubmissionId and TSM.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
                                    and TSM.StatusId='p'
                                inner join TAgency TA 
                                on TSM.AgencyId=TA.Agencyid
                                inner join TState TS 
                                on TS.StateId=TA.StateID $LOC$
                                ) and ($BeginForCYMonth$ between CYMonthStart and CYMonthEnd or $EndForCYMonth$ between CYMonthStart and CYMonthEnd)
                                and LookupId IN ('CMSO', 'EPO', 'WBLO', 'WBLO-SUB')
                                order by Lookupid
                              
                            ");
            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            if (Loc.Length == 0)
            {

                strBuild.Replace("$LOC$", Loc);
            }
            else
            {
                strBuild.Replace("$LOC$", " And " + Loc);
            }
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
        }

        /*
         *Get Program Activities set for Time tree vlaue of "Quarter 4" and "Fiscal Year "
         *
         */
        protected DataSet GetProgramAcitivitySetFY22(int iBeginForCYMonth, int iEndForCYMonth, int iFstQuarterStartMonth, int iFstQuarterEndMonth, string Loc)
         {
             StringBuilder strBuild = new StringBuilder();
             strBuild.Append(@" 
                                 select distinct TSN.name, N11,N25,(N11+N25) as N1125,N35,N45,N55, N6AT1,N6BT1,N6CT1,N71,N72,N73,
                                N6XAT1, N6XBT1, N6XCT1, N91, N101, N111, N121
                                from 
                                (select TS.name 
                                from TAgency_program_formWhen  TAPF
                                inner join TAgency  TA 
                                on TAPF.AgencyId=TA.AgencyID 
                                inner join TState TS
                                on TS.Stateid=TA.StateId $LOC$
                                where TAPF.ProgramId='SNAP-OP' and TAPF.formid='583' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)
                                ) TSN 
 
                                left join 

                                (select Temp.AgencyID, name,CellValue as N11
                                                                    from TSubmissionData583 TSD
                                inner join                                 
                                    (
                                    select TSFA.SubmissionID, TS.name, TA.AgencyID
                                    from 
                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                    case 
	                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                    from TSubmission583
		                                    where ForCYMonth between $FstQuarterStartMonth$ and $FstQuarterEndMonth$   and StatusID='P' 
                                    )  TSFA
                                    inner join
                                    (
                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                            from 
                                            (
                                            select SubmissionID,forcymonth, AgencyID,
                                            case 
                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                else (ONCYMONTH*10 + REVISION) end as weight
                                            from TSubmission583
                                            where ForCYMonth between $FstQuarterStartMonth$ and $FstQuarterEndMonth$  and StatusID='P' 
                                            ) as A
                                                group by AgencyID, forCymonth
                                                ) as B
                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth between $FstQuarterStartMonth$ and $FstQuarterEndMonth$ 
                                        inner join TAgency TA 
                                        on TA.AgencyID=B.AgencyID
                                        inner join TState TS 
                                        on TS.StateID=TA.StateID $LOC$
		                                ) Temp
	                                on Temp.SubmissionId=TSD.SubmissionID 
	                                where replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','')='11'

	                                ) Temp11
                                on  Temp11.name=TSN.name 
                                left join 

                                (
                                select TS.Name, Sum(N25) as N25,
                                        Sum(N35) as N35, Sum(N45) as N45, Sum(N55) as N55,
		                                Sum(N6AT1) as N6AT1, Sum(N6BT1) as N6BT1, Sum(N6CT1) as N6CT1,
		                                sum(N71) as N71, Sum(N72) as N72, Sum(N73) as N73,
                                        sum(N6XAT1) as N6XAT1, sum(N6XBT1) as N6XBT1, sum(N6XCT1) as N6XCT1,
                                        sum(N91) as N91, sum(N101) as N101, sum(N111) as N111, sum(N121) as N121

                                from TSubmission583 TSU
                                inner join  
                                (
                                SELECT SubmissionID,N25,N35,N45,N55, N6AT1,N6BT1,N6CT1,N71,N72,N73,
                                N6XAT1, N6XBT1, N6XCT1, N91, N101, N111, N121
                                FROM
                                (
                                select SubmissionId, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                from TSubmissionData583
                                where SubmissionId in 
                                (
                                select TSFA.SubmissionID
                                from 
                                    ( select SubmissionID, ForCyMonth,AgencyID,
	                                case 
	                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                else (ONCYMONTH*10 + REVISION) end as weight
	                                from TSubmission583
		                                where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and StatusID='P' 
                                )  TSFA
                                inner join
                                (
                                        select  AgencyID, MAX(weight) as weight
                                        from 
                                        (
                                        select SubmissionID, AgencyID,
                                        case 
                                            when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                            else (ONCYMONTH*10 + REVISION) end as weight
                                        from TSubmission583
                                        where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$  and StatusID='P' 
                                        ) as A                                             
                                        group by AgencyID
                                            ) as B
                                            on TSFA.AgencyId=B.AgencyId and TSFA.weight=B.weight and TSFA.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
	                                ) 
	
                                    ) AS SourceTable 
                                PIVOT
                                (min(cellvalue) for formcellid In(N25,N35,N45,N55, N6AT1,N6BT1,N6CT1,N71,N72,N73, N6XAT1, N6XBT1, N6XCT1, N91, N101, N111, N121)) AS PivotTable
                                ) A
                                on TSu.SubmissionId=A.SubmissionId 
                                inner join TAgency TA 
                                on TA.AgencyID=TSu.AgencyId 
                                inner join TState TS
                                on TS.StateId=TA.StateId $LOC$
                                group by TS.Name 
                                ) as Temp
                                on Temp.name=TSN.name 
                                order by TSN.name
             ");

             strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
             strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
             strBuild.Replace("$FstQuarterStartMonth$", iFstQuarterStartMonth.ToString());
             strBuild.Replace("$FstQuarterEndMonth$ ", iFstQuarterEndMonth.ToString());
             if (Loc.Length == 0)
             {

                 strBuild.Replace("$LOC$", Loc);
             }
             else
             {
                 strBuild.Replace("$LOC$", " And " + Loc);
             }
             return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString , CommandType.Text, strBuild.ToString());
         }

        protected DataSet GetProgramAcitivitySet(int iBeginForCYMonth, int iEndForCYMonth, int iFstQuarterStartMonth, int iFstQuarterEndMonth, string Loc)
        {
            StringBuilder strBuild = new StringBuilder();
            strBuild.Append(@" 
                                 select distinct TSN.name, N11,N25,(N11+N25) as N1125,N35,N45,N55, N6AT1,N6BT1,N6CT1,N71,N72,N73
                                from 
                                (select TS.name 
                                from TAgency_program_formWhen  TAPF
                                inner join TAgency  TA 
                                on TAPF.AgencyId=TA.AgencyID 
                                inner join TState TS
                                on TS.Stateid=TA.StateId $LOC$
                                where TAPF.ProgramId='SNAP-OP' and TAPF.formid='583' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)
                                ) TSN 
 
                                left join 

                                (select Temp.AgencyID, name,CellValue as N11
                                                                    from TSubmissionData583 TSD
                                inner join                                 
                                    (
                                    select TSFA.SubmissionID, TS.name, TA.AgencyID
                                    from 
                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                    case 
	                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                    from TSubmission583
		                                    where ForCYMonth between $FstQuarterStartMonth$ and $FstQuarterEndMonth$   and StatusID='P' 
                                    )  TSFA
                                    inner join
                                    (
                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                            from 
                                            (
                                            select SubmissionID,forcymonth, AgencyID,
                                            case 
                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                else (ONCYMONTH*10 + REVISION) end as weight
                                            from TSubmission583
                                            where ForCYMonth between $FstQuarterStartMonth$ and $FstQuarterEndMonth$  and StatusID='P' 
                                            ) as A
                                                group by AgencyID, forCymonth
                                                ) as B
                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth between $FstQuarterStartMonth$ and $FstQuarterEndMonth$ 
                                        inner join TAgency TA 
                                        on TA.AgencyID=B.AgencyID
                                        inner join TState TS 
                                        on TS.StateID=TA.StateID $LOC$
		                                ) Temp
	                                on Temp.SubmissionId=TSD.SubmissionID 
	                                where replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','')='11'

	                                ) Temp11
                                on  Temp11.name=TSN.name 
                                left join 

                                (
                                select TS.Name, Sum(N25) as N25,
                                        Sum(N35) as N35, Sum(N45) as N45, Sum(N55) as N55,
		                                Sum(N6AT1) as N6AT1, Sum(N6BT1) as N6BT1, Sum(N6CT1) as N6CT1,
		                                sum(N71) as N71, Sum(N72) as N72, Sum(N73) as N73

                                from TSubmission583 TSU
                                inner join  
                                (
                                SELECT SubmissionID,N25,N35,N45,N55, N6AT1,N6BT1,N6CT1,N71,N72,N73
                                FROM
                                (
                                select SubmissionId, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                from TSubmissionData583
                                where SubmissionId in 
                                (
                                select TSFA.SubmissionID
                                from 
                                    ( select SubmissionID, ForCyMonth,AgencyID,
	                                case 
	                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                else (ONCYMONTH*10 + REVISION) end as weight
	                                from TSubmission583
		                                where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and StatusID='P' 
                                )  TSFA
                                inner join
                                (
                                        select  AgencyID, MAX(weight) as weight
                                        from 
                                        (
                                        select SubmissionID, AgencyID,
                                        case 
                                            when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                            else (ONCYMONTH*10 + REVISION) end as weight
                                        from TSubmission583
                                        where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$  and StatusID='P' 
                                        ) as A                                             
                                        group by AgencyID
                                            ) as B
                                            on TSFA.AgencyId=B.AgencyId and TSFA.weight=B.weight and TSFA.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$
	                                ) 
	
                                    ) AS SourceTable 
                                PIVOT
                                (min(cellvalue) for formcellid In(N25,N35,N45,N55, N6AT1,N6BT1,N6CT1,N71,N72,N73)) AS PivotTable
                                ) A
                                on TSu.SubmissionId=A.SubmissionId 
                                inner join TAgency TA 
                                on TA.AgencyID=TSu.AgencyId 
                                inner join TState TS
                                on TS.StateId=TA.StateId $LOC$
                                group by TS.Name 
                                ) as Temp
                                on Temp.name=TSN.name 
                                order by TSN.name
             ");

            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            strBuild.Replace("$FstQuarterStartMonth$", iFstQuarterStartMonth.ToString());
            strBuild.Replace("$FstQuarterEndMonth$ ", iFstQuarterEndMonth.ToString());
            if (Loc.Length == 0)
            {

                strBuild.Replace("$LOC$", Loc);
            }
            else
            {
                strBuild.Replace("$LOC$", " And " + Loc);
            }
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
        }

        /*
         * Get the Individual Quarter value set 
         * for Quarter1, we will get required value for it 
         * for Quarter 2, 3, 4, we will get required values for them (Quarter 2,  3, 4 are the same requirement). 
         */
        protected DataSet GetIndividualQuarterSet(int CYmonthStart, int CYMonthEnd, int Index, string Loc)
         {
             StringBuilder strBuild = new StringBuilder();

             if (Index == 1)
             {
                 strBuild.Append(@"
                             
                                    select distinct forCYMonth,TSN.name, N11, N24, N34,N44,N54
                                             from
                                             (select TS.name 
                                                            from TAgency_program_formWhen  TAPF
                                                            inner join TAgency  TA 
                                                            on TAPF.AgencyId=TA.AgencyID 
                                                            inner join TState TS
                                                            on TS.Stateid=TA.StateId  $LOC$
                                                            where TAPF.ProgramId='SNAP-OP' and TAPF.formid='583' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)
                                               ) TSN
                                     left join 
                                    (select TSU.forCYmonth, TS.Name, Sum(N11) as N11, Sum(N24) as N24,
                                            Sum(N34) as N34, Sum(N44) as N44, Sum(N54) as N54
                                    from TSubmission583 TSU
                                    inner join  
                                    (
                                    SELECT SubmissionID, N11, N24,N34,N44,N54
                                    FROM
                                    (
                                    select SubmissionId, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                    from TSubmissionData583
                                    where SubmissionId in 
                                    (
                                    select TSFA.SubmissionID
                                    from 
                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                    case 
	                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                    from TSubmission583
		                                    where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$  and StatusID='P' 
                                    )  TSFA
                                    inner join
                                    (
                                            select  AgencyID, forCYmonth, MAX(weight) as weight
                                            from 
                                            (
                                            select SubmissionID,forcymonth, AgencyID,
                                            case 
                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                else (ONCYMONTH*10 + REVISION) end as weight
                                            from TSubmission583
                                            where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$   and StatusID='P' 
                                            ) as A
                                                group by AgencyID, forCymonth
                                                ) as B
                                              on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ 
                                     inner join TAgency TA 
                                     on TA.AgencyID=B.AgencyID
                                     inner join TState TS 
                                     on TS.StateID=TA.StateID $LOC$
	                                 ) 
	
                                        ) AS SourceTable 
                                    PIVOT
                                    (min(cellvalue) for formcellid In( N11, N24,N34,N44,N54)) AS PivotTable
                                    ) A
                                    on TSu.SubmissionId=A.SubmissionId 
                                    inner join TAgency TA 
                                    on TA.AgencyID=TSu.AgencyId 
                                    inner join TState TS
                                    on TS.StateId=TA.StateId 
                                    group by Forcymonth, TS.Name 
                                   ) Temp
                                    on Temp.name=TSN.name 
                                   order by TSN.name

                                      ");
                 strBuild.Replace("$BeginForCYMonth$", CYmonthStart.ToString());
                 strBuild.Replace("$EndForCYMonth$", CYMonthEnd.ToString());
                 if (Loc.Length == 0)
                 {
                     strBuild.Replace("$LOC$", Loc);
                 }
                 else
                 {
                     strBuild.Replace("$LOC$", " And " + Loc);
                 }

             }
             else
             {
                 strBuild.Append(@"
                                             select distinct forCYMonth,TSN.name, N24, N34,N44,N54
                                             from
                                             (select TS.name 
                                                            from TAgency_program_formWhen  TAPF
                                                            inner join TAgency  TA 
                                                            on TAPF.AgencyId=TA.AgencyID 
                                                            inner join TState TS
                                                            on TS.Stateid=TA.StateId  $LOC$
                                                            where TAPF.ProgramId='SNAP-OP' and TAPF.formid='583' and ($EndForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd or $BeginForCYMonth$ between TAPF.CYMonthStart and TAPF.CYMonthEnd)
                                               ) TSN
                                              left join 
                                            (                       
                   
                                                select TSU.forCYmonth, TS.Name, Sum(N24) as N24,
                                                Sum(N34) as N34, Sum(N44) as N44, Sum(N54) as N54
                                        from TSubmission583 TSU
                                        inner join  
                                        (
                                        SELECT SubmissionID, N24,N34,N44,N54
                                        FROM
                                        (
                                        select SubmissionId, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                        from TSubmissionData583
                                        where SubmissionId in 
                                        (
                                        select TSFA.SubmissionID
                                        from 
                                            ( select SubmissionID, ForCyMonth,AgencyID,
	                                        case 
	                                        when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                        else (ONCYMONTH*10 + REVISION) end as weight
	                                        from TSubmission583
		                                        where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and StatusID='P' 
                                        )  TSFA
                                        inner join
                                        (
                                                select  AgencyID, forCYmonth, MAX(weight) as weight
                                                from 
                                                (
                                                select SubmissionID,forcymonth, AgencyID,
                                                case 
                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                    else (ONCYMONTH*10 + REVISION) end as weight
                                                from TSubmission583
                                                where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$  and StatusID='P' 
                                                ) as A
                                                    group by AgencyID, forCymonth
                                                    ) as B
                                                    on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ 
                                                    inner join TAgency TA 
                                                    on TA.AgencyID=B.AgencyID
                                                    inner join TState TS 
                                                    on TS.StateID=TA.StateID $LOC$

	                                        ) 
	
                                            ) AS SourceTable 
                                        PIVOT
                                        (min(cellvalue) for formcellid In(N24,N34,N44,N54)) AS PivotTable
                                        ) A
                                        on TSu.SubmissionId=A.SubmissionId 
                                        inner join TAgency TA 
                                        on TA.AgencyID=TSu.AgencyId 
                                        inner join TState TS
                                        on TS.StateId=TA.StateId 
                                        group by Forcymonth, TS.Name 
                                   ) Temp 
                                   on Temp.name=TSN.name 
                                   order by TSN.name
                                      ");
                 strBuild.Replace("$BeginForCYMonth$", CYmonthStart.ToString());
                 strBuild.Replace("$EndForCYMonth$", CYMonthEnd.ToString());
                 if (Loc.Length == 0)
                 {
                     strBuild.Replace("$LOC$", Loc);
                 }
                 else
                 {
                     strBuild.Replace("$LOC$", " And " + Loc);
                 }

             }
             return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString());
         }

    }

}