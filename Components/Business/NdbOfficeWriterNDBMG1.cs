using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;
using System.Collections;

/**
 * Created By YWang 
 * CR 1727: 4th dimension data related report
 * MG1: choose one FY, show quarterly/semi-annual/annual data, substate by region
 * Creation Time: 201809  
 * Update: to show this report in all DB tabs  
 * **/

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBMG1 : NdbOfficeWriterReport
    {
        protected string reportLocationId;
        protected long LocationInId;
        protected int reportTime;
        public string timeList;

        public string elementList;
        protected string reportTemplatePath;
        protected int partitionId = 0;
        protected int ElementId=0;
        protected string timelistwithEmbrace = "";
        protected string cutoffCYMonth = "";
        protected string AggretationMethod = "";

        protected ExcelApplication xla = new ExcelApplication();
        protected Workbook workbook = null;

        DataSet[] dsTable = new DataSet[47];
        DataSet[] dsCodeTable = new DataSet[47];

        public NdbOfficeWriterNDBMG1()
        {
            this.ReportName = "MG1";
        }

        
        public string sql_GetCellValueAgencies = @"
select (T1.AgencyId+' '+T2.ShortName+' '+T3.Name) as SubstateName, $TimeList$ 
from
(
select AgencyId, StateId, RegionId, $TimeList$ 
from (
select AgencyId, StateId, RegionId, OnCYMonth, CellValue
from S1..TMeasure999
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and 
CYMonth in 
( $ForCYMonths$ 
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant
--where PartitionId = '$PartitionId$' and FiscalYear ='$FiscalYear$' and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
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
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and  
CYMonth in 
( $ForCYMonths$
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
--where PartitionId = '$PartitionId$' and FiscalYear ='$FiscalYear$'  and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0   
)
) as sourcetable 
pivot  (min (EstimateCode) for OnCYMonth in  
($TimeList$) 
) as pivottable ) T1 
order by T1.StateId, T1.AgencyId";

        public string sql_GetCellValueRegions = @"select RegionId,
$TimeList$ 
from ( 
select RegionId, OnCYMonth, sum(CellValue) as CellValue
from S1..TMeasure999
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and 
CYMonth in 
( $ForCYMonths$
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant
--where PartitionId = '$PartitionId$' and FiscalYear ='$FiscalYear$'  and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
)group by RegionId, OnCYMonth

) as sourcetable

pivot  (sum (CellValue) for OnCYMonth in 
($TimeList$)
) as pivottable ";

        public string sql_GetEstimationCodeRegions = @"select RegionId, $TimeList$ 
from ( 
select RegionId, OnCYMonth, case when IsUserEstimateS>0 then 'b' when IsSystemEstimateS>0 then 'a' else '' end as EstimateCode 
from 
(
select RegionId, OnCYMonth, max(cast (IsUserEstimate AS int )) as IsUserEstimateS, max(cast(IsSystemEstimate as int)) as IsSystemEstimateS 
from S1..TMeasure999 
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and 
CYMonth in 
( $ForCYMonths$ 
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
--where PartitionId = '$PartitionId$' and FiscalYear ='$FiscalYear$' and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
)group by RegionId, OnCYMonth 
) as T1 
) as sourcetable 
pivot  (min (EstimateCode) for OnCYMonth in 
($TimeList$)
) as pivottable ";

        public string sql_GetCellValueUSTotal = @"select 'US' as Location, $TimeList$  
from ( 
select OnCYMonth, sum(CellValue) as CellValue 
from S1..TMeasure999  
where ElementId ='$ElementId$' and 
CYMonth in 
(
$ForCYMonths$ 
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
--where PartitionId = '$PartitionId$' and FiscalYear ='$FiscalYear$'  and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
)group by OnCYMonth 
) as sourcetable 
pivot  (sum (CellValue) for OnCYMonth in ($TimeList$)
) as pivottable ";

        public string sql_GetCellFYTotalAgency = @"select T1.* from (
select AgencyId, StateId, RegionId, OnCYMonth, CellValue 
from S1..TMeasure999 
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and  
CYMonth in 
( $ForCYMonths$
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
--where PartitionId = $PartitionId$ and FiscalYear =$FiscalYear$  and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
)) T1 
inner join 
(
select AgencyId, Max(OnCYMonth) as OnCYMonth 
from S1..TMeasure999 
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and   
CYMonth in 
( $ForCYMonths$ 
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
--where PartitionId = $PartitionId$ and FiscalYear =$FiscalYear$  and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
)
group by AgencyId 
) T2 
On T1.AgencyId = T2.AgencyId and T1. OnCYMonth = T2.OnCYMonth 
order by T1.StateId, T1.AgencyId ";

        public string sql_GetCodeFYTotalAgency = @"select T1.* from (
select AgencyId, StateId, RegionId, OnCYMonth,  case when IsUserEstimate>0 then 'b' when IsSystemEstimate>0 then 'a' else '' end as EstimateCode 
from S1..TMeasure999 
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and 
CYMonth in 
( $ForCYMonths$
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
--where PartitionId = $PartitionId$ and FiscalYear =$FiscalYear$  and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
)) T1 
inner join 
(
select AgencyId, Max(OnCYMonth) as OnCYMonth 
from S1..TMeasure999 
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and 
CYMonth in 
( $ForCYMonths$ 
--select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
--where PartitionId = $PartitionId$ and FiscalYear =$FiscalYear$  and ForCYMonth<='$CutOffCYMonth$'  
--UNION 
--select distinct CYMonth from S1..TMeasure999 
--where ElementId like '$PartitionId$___' and FiscalYear ='$FiscalYear$' and CYMonth<='$CutOffCYMonth$' and SubmissionId>0    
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

            
            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/MG1.xlsx";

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

            //Modify the two base queries for FY total based on Aggregation Method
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
where ElementId = '$ElementId$' and RegionId = '$RegionId$' and 
CYMonth in 
( $ForCYMonths$ ) 
group by AgencyId,StateId, RegionId, FiscalYear; ";
                    sql_GetCodeFYTotalAgency = @"select AgencyId, StateId, RegionId, FiscalYear,  case when sum(Cast(IsUserEstimate AS INT))>0 then 'b' when sum(CAST(IsSystemEstimate AS INT))>0 then 'a' else '' end as EstimateCode 
from S1..TMeasure999 
where ElementId ='$ElementId$' and RegionId ='$RegionId$' and 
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
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..","S2..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S2..");
                sql_GetCellValueRegions = sql_GetCellValueRegions.Replace("S1..", "S2..");
                sql_GetEstimationCodeRegions = sql_GetEstimationCodeRegions.Replace("S1..", "S2..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S2..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S2..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S2..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S2..");

            }else if (this.DataBaseName.ToUpper() == "PUBLIC")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S3..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S3..");
                sql_GetCellValueRegions = sql_GetCellValueRegions.Replace("S1..", "S3..");
                sql_GetEstimationCodeRegions = sql_GetEstimationCodeRegions.Replace("S1..", "S3..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S3..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S3..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S3..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S3..");
            }
            else if (this.DataBaseName.ToUpper() == "YEAREND")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S2..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S2..");
                sql_GetCellValueRegions = sql_GetCellValueRegions.Replace("S1..", "S2..");
                sql_GetEstimationCodeRegions = sql_GetEstimationCodeRegions.Replace("S1..", "S2..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S2..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S2..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S2..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S2..");
            }
            else if (this.DataBaseName.ToUpper() == "GREENSHEETS")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S4..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S4..");
                sql_GetCellValueRegions = sql_GetCellValueRegions.Replace("S1..", "S4..");
                sql_GetEstimationCodeRegions = sql_GetEstimationCodeRegions.Replace("S1..", "S4..");
                sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("S1..", "S4..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S4..");
                sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S4..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S4..");
            }


            //fiscal year
            //reportTime = Int32.Parse(TimeIn.Replace(",", ""));
            //GetTimeList();
            timelistwithEmbrace = "[" + this.TimeList.Replace(",", "],[") + "]";
            string[] timelist = TimeList.Split(',');

            sql_ForCYMonthList = sql_ForCYMonthList.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString());

            string forCYMonthList = GetForCYMonthList(sql_ForCYMonthList);

           


            sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetCellValueRegions = sql_GetCellValueRegions.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetEstimationCodeRegions = sql_GetEstimationCodeRegions.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetCellValueUSTotal = sql_GetCellValueUSTotal.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$TimeList$", timelistwithEmbrace).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);
            
            //DataSet ds_All = new DataSet();
            xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

            workbook = xla.Open(reportTemplatePath);

            workbook.Worksheets[0].Cells["A1"].Value = workbook.Worksheets[0].Cells["A1"].Value.ToString().Replace("$DATABASENAME$", this.DataBaseName+" Database");

            
            //If less than 7 years with 28 quarters' data, needs to remove extra columns in template, and move the FY columns to left
            if (timelist.Count() < 28) {
                Area area = workbook.Worksheets[0].CreateArea("BF4:BG21");
                CopyPasteProperties cpProp = workbook.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.AllPlusRowHeightAndColumnWidth);
                workbook.Worksheets[0].CopyPaste(3, timelist.Count() * 2 + 1, area, cpProp);
                area.ClearContent();

                int startcolumn = (timelist.Count() * 2 + 3 > 17) ? (timelist.Count() * 2 + 3) : 17;
                //Clear the border lines from the second page if timelist is shorter than 8

                area = workbook.Worksheets[0].CreateArea(3, startcolumn, 21, 60);
                Style whitespacestyle = workbook.Worksheets[0].Cells["R2"].Style;
                area.SetStyle(whitespacestyle);

                //if (timelist.Count() <= 6) //Clear the extra border line between row 3 and row 4
                //{
                //    area = workbook.Worksheets[0].CreateArea(2, 0, 1, 17);
                //    area.SetStyle(whitespacestyle);

                //    area = workbook.Worksheets[0].CreateArea(3, 0, 1, timelist.Count() * 2 + 3);
                //    area.BorderAround[Border.Part.Top].Color = area.BorderAround[Border.Part.Bottom].Color;
                //    area.BorderAround[Border.Part.Top].Style = area.BorderAround[Border.Part.Bottom].Style;

                //}

                int numofColumn = 17; //Titile column
                int numofDataColumn = timelist.Count() * 2 + 3; //Data column
                numofColumn = (numofDataColumn > numofColumn) ? numofDataColumn : numofColumn;
                workbook.Worksheets[0].PageSetup.PrintArea = workbook.Worksheets[0].CreateArea(0, 0, 24, numofColumn);

            }

            

            xlw.Open(xla, workbook);

            int datasourceindex = 1;

            DataBindingProperties bindingProperties = xlw.CreateDataBindingProperties();
            bindingProperties.MaxRows = 500;
            //bindingProperties.WorksheetName = "MG1";

            

            for (int i = -8; i < 0; i++)
            {
                string sql_CellValueEachRegion = sql_GetCellValueAgencies.Replace("$RegionId$", i.ToString());
                string sql_EstimationCodeEachRegion = sql_GetEstimationCodeAgencies.Replace("$RegionId$", i.ToString());
                dsTable[datasourceindex] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_CellValueEachRegion);
                dsCodeTable[datasourceindex] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_EstimationCodeEachRegion);

                string datasourcename = "T" + datasourceindex.ToString();
                string codedatasourcename = "S" + datasourceindex.ToString();
                xlw.BindData(dsTable[datasourceindex].Tables[0], datasourcename, bindingProperties);
                xlw.BindData(dsCodeTable[datasourceindex].Tables[0], codedatasourcename, bindingProperties);

                datasourceindex++;
            }

            //region total
            for (int i = -8; i < 0; i++)
            {
                string sql_CellValueRegionTotal = sql_GetCellValueRegions.Replace("$RegionId$", i.ToString());
                string sql_EstimationCodeRegionTotal = sql_GetEstimationCodeRegions.Replace("$RegionId$", i.ToString());
                dsTable[datasourceindex] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_CellValueRegionTotal);
                dsCodeTable[datasourceindex] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_EstimationCodeRegionTotal);

                string datasourcename = "T" + datasourceindex.ToString();
                string codedatasourcename = "S" + datasourceindex.ToString();
                xlw.BindData(dsTable[datasourceindex].Tables[0], datasourcename, bindingProperties);
                xlw.BindData(dsCodeTable[datasourceindex].Tables[0], codedatasourcename, bindingProperties);

                datasourceindex++;
            }

            //us total
            dsTable[datasourceindex] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetCellValueUSTotal);
            string datasourceUS = "T" + datasourceindex.ToString();
            xlw.BindData(dsTable[datasourceindex].Tables[0], datasourceUS, bindingProperties);
            datasourceindex++;

            //FY Column, state level value
            for (int i = -8; i < 0; i++)
            {
                
                string sql_CellValueFYTotalAgency = sql_GetCellFYTotalAgency.Replace("$RegionId$", i.ToString());
                string sql_CodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("$RegionId$", i.ToString());

                

                dsTable[datasourceindex] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_CellValueFYTotalAgency);
                dsCodeTable[datasourceindex] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_CodeFYTotalAgency);

                string datasourcename = "T" + datasourceindex.ToString();
                string codedatasourcename = "S" + datasourceindex.ToString();

                xlw.BindData(dsTable[datasourceindex].Tables[0], datasourcename, bindingProperties);
                xlw.BindData(dsCodeTable[datasourceindex].Tables[0], codedatasourcename, bindingProperties);

                datasourceindex++;
            }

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
            //xlw.BindData(ds_All,)

            return xlw;
        }

        protected void getAggregationType()
        {
            string sql = "select AggregateMethod from D2I..TElement Where ElementId ='+"+ this.ElementList + "'";
            this.AggretationMethod = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();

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

        protected void GetTimeList2()
        {
            this.ElementList = ElementList.Replace(",", "").Replace("::","");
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
            if (this.TimeList.Length>0)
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

        protected override void GetTimeList()
        {
            

        }

        protected override void GetLocationList()
        {


        }
    }
}