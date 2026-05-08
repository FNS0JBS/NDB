using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBMG4 : NdbOfficeWriterReport
    {
        protected string reportLocationId;
        protected long LocationInId;
        protected int reportTime;
        public string timeList;

        public string elementList;
        protected string reportTemplatePath;
        protected int partitionId = 0;
        protected int ElementId = 0;
        protected string timelistwithEmbrace = "";
        protected string cutoffCYMonth = "";
        protected string AggretationMethod = "";

        protected ExcelApplication xla = new ExcelApplication();
        protected Workbook workbook = null;

        DataSet dsTable = new DataSet();
        DataSet dsCodeTable = new DataSet();
        DataSet dsTableFY = new DataSet();
        DataSet dsCodeTableFY = new DataSet();
        DataSet dsUSTotal = new DataSet();
        DataSet dsCodeUSTotal = new DataSet();

        public NdbOfficeWriterNDBMG4()
        {
            this.ReportName = "MG4";
        }

        public string sql_GetCellValueAgencies = @"
select (T1.AgencyId+' '+T2.ShortName+' '+T3.Name) as SubstateName, $TimeList$ 
from
(
select AgencyId, StateId, RegionId, $TimeList$ 
from (
select AgencyId, StateId, RegionId, OnCYMonth, CellValue
from S1..TMeasure999
where ElementId ='$ElementId$' and 
CYMonth in 
( $ForCYMonths$ 
)
) as sourcetable
pivot  (sum (CellValue) for OnCYMonth in ($TimeList$)) as pivottable ) T1
inner join D2I..TState T2
On T1.StateId = T2.StateId
inner join D2I..TAgency T3
On T1.AgencyId = T3.AgencyId
order by T2.StateId, T3.AgencyId";

        public string sql_GetEstimationCodeAgencies = @"select T1.AgencyId, $TimeList$ 
from
(
select AgencyId, StateId, RegionId, $TimeList$ 
from (
select AgencyId, StateId, RegionId, OnCYMonth, case when IsUserEstimate>0 then 'b' when IsSystemEstimate>0 then 'a' else '' end as EstimateCode 
from S1..TMeasure999 
where ElementId ='$ElementId$'  and  
CYMonth in 
( $ForCYMonths$ 
)
) as sourcetable 
pivot  (min (EstimateCode) for OnCYMonth in  
($TimeList$) 
) as pivottable ) T1 
order by T1.StateId, T1.AgencyId";

        public string sql_GetCellValueUSTotal = @"select 'US' as Location, $TimeList$  
from ( 
select OnCYMonth, sum(CellValue) as CellValue 
from S1..TMeasure999  
where ElementId ='$ElementId$' and 
CYMonth in 
(
$ForCYMonths$    
)group by OnCYMonth 
) as sourcetable 
pivot  (sum (CellValue) for OnCYMonth in ($TimeList$)
) as pivottable ";

        public string sql_GetCellFYTotalAgency = @"select T1.* from (
select AgencyId, StateId, RegionId, OnCYMonth, CellValue 
from S1..TMeasure999 
where ElementId ='$ElementId$' and  
CYMonth in 
( $ForCYMonths$   
)) T1 
inner join 
(
select AgencyId, Max(OnCYMonth) as OnCYMonth 
from S1..TMeasure999 
where ElementId ='$ElementId$' and    
CYMonth in 
( $ForCYMonths$     
)
group by AgencyId 
) T2 
On T1.AgencyId = T2.AgencyId and T1. OnCYMonth = T2.OnCYMonth 
order by T1.StateId, T1.AgencyId ";

        public string sql_GetCodeFYTotalAgency = @"select T1.* from (
select AgencyId, StateId, RegionId, OnCYMonth,  case when IsUserEstimate>0 then 'b' when IsSystemEstimate>0 then 'a' else '' end as EstimateCode 
from S1..TMeasure999 
where ElementId ='$ElementId$' and 
CYMonth in 
( $ForCYMonths$    
)) T1 
inner join 
(
select AgencyId, Max(OnCYMonth) as OnCYMonth 
from S1..TMeasure999 
where ElementId ='$ElementId$' and 
CYMonth in 
( $ForCYMonths$     
)
group by AgencyId 
) T2 
On T1.AgencyId = T2.AgencyId and T1. OnCYMonth = T2.OnCYMonth 
order by stateId, agencyId";


        string sql_ForCYMonthList =
@"select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
where PartitionId = '$PartitionId$' and FiscalYear = '$FiscalYear$' and ForCYMonth<= '$CutOffCYMonth$' 
UNION 
select distinct CYMonth from S1..TMeasure999 
where ElementId like '$PartitionId$___' and FiscalYear = '$FiscalYear$' and CYMonth<= '$CutOffCYMonth$' and SubmissionId> 0";


        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/MG4.xlsx";

            string sql_cutoffCYMonth = "SELECT CYMonthEnd from m1..TNDBDataBase Where NdbDatabaseId = '" + this.DataBaseName.ToUpper() + "'";
            cutoffCYMonth = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql_cutoffCYMonth).ToString();

            GetTimeList2();

            string sql_ElementDescription = @"SELECT D2I.dbo.FTrimElementDescription(MIN(Description))
FROM [m1].[dbo].[TElement_ElementCategory]
where ElementId = '$ElementId$' and 
CYMonthStart=(select max(CYMonthStart) from [m1].[dbo].[TElement_ElementCategory]
where ElementId = '$ElementId$') ".Replace("$ElementId$", this.ElementList);

            //Wrong combination of Year and Element, show no data available
            if (this.TimeList.Length == 0)
            {

                xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

                workbook = xla.Open(reportTemplatePath);

                workbook.Worksheets[0].Cells["A1"].Value = workbook.Worksheets[0].Cells["A1"].Value.ToString().Replace("$DATABASENAME$", this.DataBaseName + " Database");

                Area area1 = workbook.Worksheets[0].CreateArea("A4:BG24");
                area1.ClearContent();
                workbook.Worksheets[0].Cells["A4"].Value = "No Data Available";


                xlw.Open(xla, workbook);
                DataBindingProperties bindingProperties1 = xlw.CreateDataBindingProperties();
                bindingProperties1.MaxRows = 500;
                string yeardatasource1 = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt");//"FY " + reportTime;
                xlw.BindCellData(yeardatasource1, "Time", bindingProperties1);

                string generatedatetime1 = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                xlw.BindCellData(generatedatetime1, "generationTime", bindingProperties1);


                string Title1 = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql_ElementDescription).ToString();
                xlw.BindCellData(Title1, "TITLE", bindingProperties1);

                xlw.RemoveExtraDataMarkers = true;
                xlw.PreserveStrings = true;

                xlw.Process();


                return xlw;
            }

            getAggregationType();
            switch (AggretationMethod)
            {
                case "BB":
                    //For 'Begining Balance', use the earlist OnCYMonth
                    sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("Max(OnCYMonth)", "Min(OnCYMonth)");
                    sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("Max(OnCYMonth)", "Min(OnCYMonth)");
                    break;
                case "S":
                    //For 'Sum', use the sum of the values for the applicable ForCYMonths(different cutoff will lead to different ForCYMonth Lists)
                    sql_GetCellFYTotalAgency =
@"select AgencyId, StateId, RegionId, FiscalYear, sum(CellValue) as CellValue
from S1..TMeasure999
where ElementId = '$ElementId$' and 
CYMonth in 
( $ForCYMonths$ ) 
group by AgencyId,StateId, RegionId, FiscalYear; ";
                    sql_GetCodeFYTotalAgency = @"select AgencyId, StateId, RegionId, FiscalYear,  case when sum(Cast(IsUserEstimate AS INT))>0 then 'b' when sum(CAST(IsSystemEstimate AS INT))>0 then 'a' else '' end as EstimateCode 
from S1..TMeasure999 
where ElementId ='$ElementId$' and 
CYMonth in 
( $ForCYMonths$ 
) 
group by AgencyId,StateId, RegionId, FiscalYear; ";
                    break;
                default:
                    //for 'PTD' and 'EB', use the latest OnCYMonth 
                    break;
            }

            if (this.DataBaseName.ToUpper() == "PRELOAD")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S2..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S2..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S2..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S2..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S2..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S2..");

            }
            else if (this.DataBaseName.ToUpper() == "PUBLIC")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S3..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S3..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S3..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S3..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S3..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S3..");
            }
            else if (this.DataBaseName.ToUpper() == "YEAREND")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S2..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S2..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S2..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S2..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S2..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S2..");
            }
            else if (this.DataBaseName.ToUpper() == "GREENSHEETS")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S4..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S4..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S4..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S4..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S4..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S4..");
            }

            timelistwithEmbrace = "[" + this.TimeList.Replace(",", "],[") + "]";
            string[] timelist = TimeList.Split(',');

            sql_ForCYMonthList = sql_ForCYMonthList.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString());

            string forCYMonthList = GetForCYMonthList(sql_ForCYMonthList);

            sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);

            xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

            workbook = xla.Open(reportTemplatePath);

            workbook.Worksheets[0].Cells["A1"].Value = workbook.Worksheets[0].Cells["A1"].Value.ToString().Replace("$DATABASENAME$", this.DataBaseName + " Database");

            //If less than 7 years with 28 quarters' data, needs to remove extra columns in template, and move the FY columns to left
            if (timelist.Count() < 28)
            {
                Area area = workbook.Worksheets[0].CreateArea("BF4:BG6");
                CopyPasteProperties cpProp = workbook.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.AllPlusRowHeightAndColumnWidth);
                workbook.Worksheets[0].CopyPaste(3, timelist.Count() * 2 + 1, area, cpProp);
                area.ClearContent();

                int startcolumn = (timelist.Count() * 2 + 3 > 17) ? (timelist.Count() * 2 + 3) : 17;
                //Clear the border lines from the second page if timelist is shorter than 8

                area = workbook.Worksheets[0].CreateArea(3, startcolumn, 21, 60);
                Style whitespacestyle = workbook.Worksheets[0].Cells["R2"].Style;
                area.SetStyle(whitespacestyle);
                
                int numofColumn = 17; //Titile column
                int numofDataColumn = timelist.Count() * 2 + 3; //Data column
                numofColumn = (numofDataColumn > numofColumn) ? numofDataColumn : numofColumn;
                workbook.Worksheets[0].PageSetup.PrintArea = workbook.Worksheets[0].CreateArea(0, 0, 24, numofColumn);

            }

            xlw.Open(xla, workbook);
            DataBindingProperties bindingProperties = xlw.CreateDataBindingProperties();
            bindingProperties.MaxRows = 500;

            dsTable = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetCellValueAgencies);
            dsCodeTable = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetEstimationCodeAgencies);

            string datasourcename_Agency = "T1" ;
            string codedatasourcename_Agency = "S1" ;
            xlw.BindData(dsTable.Tables[0], datasourcename_Agency, bindingProperties);
            xlw.BindData(dsCodeTable.Tables[0], codedatasourcename_Agency, bindingProperties);

            dsUSTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetCellValueUSTotal);
            string datasourceUS = "T17" ;
            xlw.BindData(dsUSTotal.Tables[0], datasourceUS, bindingProperties);

            dsTableFY = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetCellFYTotalAgency);
            dsCodeTableFY = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetCodeFYTotalAgency);

            string datasourcename_FY = "T18" ;
            string codedatasourcename_FY = "S18" ;

            xlw.BindData(dsTableFY.Tables[0], datasourcename_FY, bindingProperties);
            xlw.BindData(dsCodeTableFY.Tables[0], codedatasourcename_FY, bindingProperties);



            for (int i = 1; i <= timelist.Length; i++)
            {
                string datasource = "COL" + i.ToString();
                xlw.BindCellData(getTimeDescription(timelist[i - 1]), datasource, bindingProperties);
            }
            string yeardatasource = "FY " + reportTime;
            xlw.BindCellData(yeardatasource, "FiscalYear", bindingProperties);

            string timedatasource = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt");
            xlw.BindCellData(timedatasource, "Time", bindingProperties);

            string generatedatetime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            xlw.BindCellData(generatedatetime, "generationTime", bindingProperties);


            string Title = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql_ElementDescription).ToString();
            xlw.BindCellData(Title, "TITLE", bindingProperties);

            xlw.RemoveExtraDataMarkers = true;
            xlw.PreserveStrings = true;

            xlw.Process();

            return xlw;
        }

        protected string GetForCYMonthList(string sql_getForCYMonth)
        {
            string result = "";

            StringBuilder timeliststring2 = new StringBuilder();
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_getForCYMonth);
            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                timeliststring2.Append(ds.Tables[0].Rows[i][0]).Append(",");
            }
            result = timeliststring2.ToString();
            if (result.Length > 0)
                result = result.Remove(result.Length - 1);//remove the last comma
            return result;
        }

        protected void getAggregationType()
        {
            string sql = "select AggregateMethod from D2I..TElement Where ElementId ='+" + this.ElementList + "'";
            this.AggretationMethod = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();

        }
        protected void GetTimeList2()
        {
            this.ElementList = ElementList.Replace(",", "").Replace("::", "");
            ElementId = Int32.Parse(ElementList);
            partitionId = ElementId / 1000;


            reportTime = Int32.Parse(TimeIn.Replace(",", ""));

            string startFiscalYear = reportTime.ToString();
            string sql_timelist = "";
            if (this.DataBaseName.ToUpper() == "ANALYSIS")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S1..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
            }
            else if (this.DataBaseName.ToUpper() == "PRELOAD")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
            }
            else if (this.DataBaseName.ToUpper() == "YEAREND")
            {//add more timelist
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) "
                                + " UNION select distinct OnCYMonth from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0 " + " and CYMonth<= " + cutoffCYMonth;
            }
            else if (this.DataBaseName.ToUpper() == "PUBLIC")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S3..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
            }
            else if (this.DataBaseName.ToUpper() == "GREENSHEETS")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S4..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
            }

            StringBuilder timeliststring = new StringBuilder();
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_timelist);
            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                timeliststring.Append(ds.Tables[0].Rows[i][0]).Append(",");
            }
            this.TimeList = timeliststring.ToString();
            if (this.TimeList.Length > 0)
                this.TimeList = this.TimeList.Remove(this.TimeList.Length - 1);//remove the last comma



        }

        public string getTimeDescription(string timeStr)
        {
            timeStr = timeStr.Replace(",", "");
            if (timeStr.IndexOf("Q") > 0)
                return timeStr.Substring(0, 4) + " Qtr. " + timeStr.Substring(5, 1).ToString();

            if (timeStr.Length < 6)
                return "FY " + timeStr;

            return new DateTime(Convert.ToInt32(timeStr.Substring(0, 4)), Convert.ToInt32(timeStr.Substring(4, 2)), 1).ToString("MMM yyyy");
        }

        protected override void GetLocationList()
        {
            
        }

        protected override void GetTimeList()
        {
            
        }
    }
}