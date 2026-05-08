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
    public class NdbOfficeWriterNDBMG3 : NdbOfficeWriterReport
    {

        protected string reportLocationId;
        protected long LocationInId;
        protected int reportTime, reportTimePFY, reportTimePPFY;
        public string timeList;
        public string TimeList2="", TimeList3="";
        protected int startdate, enddate;
        protected string submissionFrequency="", startdatedescription="";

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
        DataSet dsTableFY1 = new DataSet();
        DataSet dsTableFY2 = new DataSet();
        DataSet dsTableFY3 = new DataSet();

        DataSet dsCodeTableFY = new DataSet();

        protected string sql_GetCellValueAgencies = @"With TB1 As 
(select T1.FiscalQuarter, T1.OnCYMonth, T1.Sequence, sum(T2.CellValue) as Value from 
(values $TimeList1$) T1(FiscalQuarter, OnCYMonth, Sequence) 
left join S1..TMeasure999 T2 
On T1.OnCYMonth = T2.OnCyMonth $LocationFilter$ and T2.ElementId='$ElementId$' and T2.CYMonth in ($ForCYMonthList1$) 
group by T1.FiscalQuarter, T1.OnCYMonth, T1.Sequence), 

TB2 AS (select T1.FiscalQuarter, T1.OnCYMonth, sum(T2.CellValue) as Value from 
(values  $TimeList2$) T1(FiscalQuarter, OnCYMonth) 
left join S1..TMeasure999 T2 
On T1.OnCYMonth = T2.OnCyMonth $LocationFilter$ and  T2.ElementId='$ElementId$' and T2.CYMonth in ($ForCYMonthList2$) 
group by T1.FiscalQuarter, T1.OnCYMonth), 

TB3 AS (select T1.FiscalQuarter, T1.OnCYMonth, sum(T2.CellValue) as Value from  
(values  $TimeList3$) T1(FiscalQuarter, OnCYMonth) 
left join S1..TMeasure999 T2 
On T1.OnCYMonth = T2.OnCyMonth $LocationFilter$ and T2.ElementId='$ElementId$' and T2.CYMonth in ($ForCYMonthList3$) 
group by T1.FiscalQuarter, T1.OnCYMonth) 

select * from TB1  
full join TB2 on TB1.FiscalQuarter =TB2.FiscalQuarter 
full join TB3 on TB3.FiscalQuarter=TB1.FiscalQuarter  
order by TB1.Sequence";

        protected string sql_GetEstimationCodeAgencies = @"With TB1 As 
(select T1.FiscalQuarter, T1.OnCYMonth, T1.Sequence, case when Sum(Cast(IsUserEstimate as int))>0 then 'b' when Sum(cast(IsSystemEstimate as int))>0 then 'a' else '' end as EstimateCode from 
(values $TimeList1$) T1(FiscalQuarter, OnCYMonth, Sequence) 
left join S1..TMeasure999 T2 
On T1.OnCYMonth = T2.OnCyMonth $LocationFilter$ and T2.ElementId='$ElementId$' and T2.CYMonth in ($ForCYMonthList1$) 
group by T1.FiscalQuarter, T1.OnCYMonth, T1.Sequence), 

TB2 AS (select T1.FiscalQuarter, T1.OnCYMonth, case when Sum(Cast(IsUserEstimate as int))>0 then 'b' when Sum(cast(IsSystemEstimate as int))>0 then 'a' else '' end as EstimateCode from 
(values  $TimeList2$) T1(FiscalQuarter, OnCYMonth) 
left join S1..TMeasure999 T2 
On T1.OnCYMonth = T2.OnCyMonth $LocationFilter$ and  T2.ElementId='$ElementId$' and T2.CYMonth in ($ForCYMonthList2$) 
group by T1.FiscalQuarter, T1.OnCYMonth), 

TB3 AS (select T1.FiscalQuarter, T1.OnCYMonth, case when Sum(Cast(IsUserEstimate as int))>0 then 'b' when Sum(cast(IsSystemEstimate as int))>0 then 'a' else '' end as EstimateCode from  
(values  $TimeList3$) T1(FiscalQuarter, OnCYMonth) 
left join S1..TMeasure999 T2 
On T1.OnCYMonth = T2.OnCyMonth $LocationFilter$ and T2.ElementId='$ElementId$' and T2.CYMonth in ($ForCYMonthList3$) 
group by T1.FiscalQuarter, T1.OnCYMonth) 

select * from TB1  
full join TB2 on TB1.FiscalQuarter =TB2.FiscalQuarter 
full join TB3 on TB3.FiscalQuarter=TB1.FiscalQuarter  
order by TB1.Sequence";

        protected string sql_GetCellFYTotalAgency = @"With T1 As (select AgencyId, OnCYMonth, cellvalue, IsUserEstimate, IsSystemEstimate from S1..TMeasure999 
where ElementId ='$ElementId$' $LocationFilter$ and CYMonth in ($ForCYMonthList$) 
),  
 T2 as (select AgencyId, max(ONCYMonth) as OnCYMonth from S1..TMeasure999 
where ElementId ='$ElementId$' $LocationFilter$ and CYMonth in ($ForCYMonthList$) 
group by AgencyId 
) 

select sum(cellvalue), case when Sum(Cast(IsUserEstimate as int))>0 then 'b' when Sum(cast(IsSystemEstimate as int))>0 then 'a' else '' end as EstimateCode  
from T1 inner join T2 
on T1.AgencyId =T2.AgencyId and T1.OnCYMonth = T2.OnCYMonth";
//        protected string sql_GetCodeFYTotalAgency = @"With T1 As (select AgencyId, OnCYMonth, IsUserEstimate, IsSystemEstimate from S1..TMeasure999 
//where ElementId ='$ElementId$' $LocationFilter$ and CYMonth in ($ForCYMonthList$) 
//),  
// T2 as (select AgencyId, max(ONCYMonth)as OnCYMonth from S1..TMeasure999 
//where ElementId ='$ElementId$' $LocationFilter$ and CYMonth in ($ForCYMonthList$) 
//group by AgencyId 
//) 

//select case when Sum(Cast(IsUserEstimate as int))>0 then 'b' when Sum(cast(IsSystemEstimate as int))>0 then 'a' else '' end as EstimateCode  
//from T1 inner join T2 
//on T1.AgencyId =T2.AgencyId and T1.OnCYMonth = T2.OnCYMonth";

        protected string sql_FYTotal1 = "", sql_FYTotal2 = "", sql_FYTotal3 = "";

        string sql_ForCYMonthList =
@"select distinct ForCYMonth from D2I..TProgram_formMultiGrant 
where PartitionId = '$PartitionId$' and FiscalYear = '$FiscalYear$' and ForCYMonth<= '$CutOffCYMonth$' 
UNION 
select distinct CYMonth from S1..TMeasure999 
where ElementId like '$PartitionId$___' and FiscalYear = '$FiscalYear$' and CYMonth<= '$CutOffCYMonth$' and SubmissionId> 0";

        public NdbOfficeWriterNDBMG3()
        {
            this.ReportName = "MG3";
        }

        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {

            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/MG3.xlsx";

            string sql_cutoffCYMonth = "SELECT CYMonthEnd from m1..TNDBDataBase Where NdbDatabaseId = '" + this.DataBaseName.ToUpper() + "'";
            cutoffCYMonth = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql_cutoffCYMonth).ToString();

            GetTimeList2();

            string sql_ElementDescription = @"SELECT D2I.dbo.FTrimElementDescription(MIN(Description)) 
FROM [m1].[dbo].[TElement_ElementCategory] 
where ElementId = '$ElementId$' and  
CYMonthStart=(select max(CYMonthStart) from [m1].[dbo].[TElement_ElementCategory] 
where ElementId = '$ElementId$') ".Replace("$ElementId$", this.ElementList);

            string StartNote = "";

            //Wrong combination of Year and Element, show no data available
            if (this.TimeList.Length == 0 && this.TimeList2.Length == 0 && this.TimeList3.Length == 0)
            {

                xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

                workbook = xla.Open(reportTemplatePath);

                workbook.Worksheets[0].Cells["A1"].Value = workbook.Worksheets[0].Cells["A1"].Value.ToString().Replace("$DATABASENAME$", this.DataBaseName + " Database");

                Area area1 = workbook.Worksheets[0].CreateArea("A5:G7");
                area1.ClearContent();
                workbook.Worksheets[0].Cells["A5"].Value = "No Data Available";


                xlw.Open(xla, workbook);
                DataBindingProperties bindingProperties1 = xlw.CreateDataBindingProperties();
                bindingProperties1.MaxRows = 500;
                string yeardatasource1 = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt");//"FY " + reportTime;
                xlw.BindCellData(yeardatasource1, "Time", bindingProperties1);

                string generatedatetime1 = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                xlw.BindCellData(generatedatetime1, "generationTime", bindingProperties1);


                string Title1 = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql_ElementDescription).ToString();
                xlw.BindCellData(Title1, "TITLE", bindingProperties1);
                string locationinfo = GetLocationName();
                xlw.BindCellData(locationinfo, "LocationInfo", bindingProperties1);

                xlw.RemoveExtraDataMarkers = true;
                xlw.PreserveStrings = true;

                xlw.Process();


                return xlw;
            }
            else
            {
                

                xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

                workbook = xla.Open(reportTemplatePath);

                workbook.Worksheets[0].Cells["A1"].Value = workbook.Worksheets[0].Cells["A1"].Value.ToString().Replace("$DATABASENAME$", this.DataBaseName + " Database");

                xlw.Open(xla, workbook);
                DataBindingProperties bindingProperties = xlw.CreateDataBindingProperties();
                bindingProperties.MaxRows = 500;
                
                xlw.BindCellData("FY " + reportTimePPFY.ToString(), "COL1", bindingProperties);
                xlw.BindCellData("FY " + reportTimePFY.ToString(), "COL2", bindingProperties);
                xlw.BindCellData("FY " + reportTime.ToString(), "COL3", bindingProperties);
                
                string timedatasource = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt");
                xlw.BindCellData(timedatasource, "Time", bindingProperties);

                string generatedatetime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                xlw.BindCellData(generatedatetime, "generationTime", bindingProperties);
                
                string Title = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql_ElementDescription).ToString();
                xlw.BindCellData(Title, "TITLE", bindingProperties);

                string locationinfo = GetLocationName();
                xlw.BindCellData(locationinfo, "LocationInfo", bindingProperties);

                if (this.TimeList3.Length == 0 && reportTimePPFY * 100 < startdate)
                {
                    if (startdatedescription.Length > 0)
                        StartNote = "This program and form only starts from " + startdatedescription;
                    else
                        StartNote = "This program and form only starts from " + startdate;
                }
                xlw.BindCellData(StartNote, "StartNote", bindingProperties);

                PrepareQueries();

                dsTable = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetCellValueAgencies);
                dsCodeTable = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_GetEstimationCodeAgencies);
                string datasourcename_Quarters = "T1";
                string codedatasourcename_Quarters = "S1";
                xlw.BindData(dsTable.Tables[0], datasourcename_Quarters, bindingProperties);
                xlw.BindData(dsCodeTable.Tables[0], codedatasourcename_Quarters, bindingProperties);

                dsTableFY1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_FYTotal1);
                dsTableFY2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_FYTotal2);
                dsTableFY3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_FYTotal3);

                xlw.BindData(dsTableFY1.Tables[0], "T2", bindingProperties);
                xlw.BindData(dsTableFY2.Tables[0], "T3", bindingProperties);
                xlw.BindData(dsTableFY3.Tables[0], "T4", bindingProperties);

                


                xlw.RemoveExtraDataMarkers = true;
                xlw.PreserveStrings = true;

                xlw.Process();

                return xlw;

            }

        }

        protected void PrepareQueries()
        {
            //sql_GetCellValueAgencies = 

            getAggregationType();
            switch (AggretationMethod)
            {
                case "BB":
                    //For 'Begining Balance', use the earlist OnCYMonth
                    sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("max(ONCYMonth)", "Min(OnCYMonth)");
                    //sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("Max(OnCYMonth)", "Min(OnCYMonth)");
                    break;
                case "S":
                    //For 'Sum', use the sum of the values for the applicable ForCYMonths(different cutoff will lead to different ForCYMonth Lists)
                    sql_GetCellFYTotalAgency =
@"Select sum(cellvalue) as SumValue, case when sum(Cast(IsUserEstimate AS INT))>0 then 'b' when sum(CAST(IsSystemEstimate AS INT))>0 then 'a' else '' end as EstimateCode 
from S1..TMeasure999
where ElementId ='$ElementId$' $LocationFilter$ and CYMonth in ($ForCYMonthList$); ";
//                    sql_GetCodeFYTotalAgency = @"select  
//from S1..TMeasure999 
//where ElementId ='$ElementId$' $LocationFilter$ and CYMonth in ( $ForCYMonthList$ ); ";
                    break;
                default:
                    //for 'PTD' and 'EB', use the latest OnCYMonth 
                    break;
            }

            if (this.DataBaseName.ToUpper() == "PRELOAD")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S2..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S2..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S2..");
                //sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S2..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S2..");

            }
            else if (this.DataBaseName.ToUpper() == "PUBLIC")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S3..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S3..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S3..");
                //sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S3..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S3..");
            }
            else if (this.DataBaseName.ToUpper() == "YEAREND")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S2..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S2..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S2..");
                //sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S2..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S2..");
            }
            else if (this.DataBaseName.ToUpper() == "GREENSHEETS")
            {
                sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("S1..", "S4..");
                sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("S1..", "S4..");
                sql_GetCellFYTotalAgency = sql_GetCellFYTotalAgency.Replace("S1..", "S4..");
                //sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("S1..", "S4..");
                sql_ForCYMonthList = sql_ForCYMonthList.Replace("S1..", "S4..");
            }

            string[] timelist1 = TimeList.Split(',');
            string[] timelist2 = TimeList2.Split(',');
            string[] timelist3 = TimeList3.Split(',');
            int maxNofQ = timelist3.Length;
            if (maxNofQ < timelist2.Length) maxNofQ = timelist2.Length;
            if (maxNofQ < timelist1.Length) maxNofQ = timelist1.Length;
            string OnCYMonthList1 = "";
            string OnCYMonthList2 = "";
            string OnCYMonthList3 = "";

            int currentindex = 0;
            for (int i = 1; i <= maxNofQ; i++)
            {
                switch (submissionFrequency)
                {
                    case "Q":
                        currentindex = currentindex + 1;
                        break;
                    case "S":
                        currentindex = currentindex + 2;
                        break;
                    case "A":
                        currentindex = currentindex + 4;
                        break;
                    default:
                        currentindex = currentindex + 1;
                        break;
                }
                if (timelist1.Length >= i && timelist1[i-1].Length > 0)
                    OnCYMonthList1 = OnCYMonthList1 + "('Q" + currentindex + "', " + timelist1[i - 1] + ", " + currentindex+"), ";
                else
                    // timelist1 will always have the full length of all quarters as well as one more column of the number value of quarter
                    OnCYMonthList1 = OnCYMonthList1 + "('Q" + currentindex + "', NULL, " + currentindex +"), ";

                if (timelist2.Length >= i && timelist2[i - 1].Length > 0)
                    OnCYMonthList2 = OnCYMonthList2 + "('Q" + currentindex + "', " + timelist2[i - 1] + "), ";
                else
                {
                    if (i == 1) //if timelist2 is empty, pull one NULL place holder
                        OnCYMonthList2 = OnCYMonthList2 + "('Q" + currentindex + "', NULL), ";
                }

                if (timelist3.Length >= i && timelist3[i - 1].Length > 0)
                    OnCYMonthList3 = OnCYMonthList3 + "('Q" + currentindex + "', " + timelist3[i - 1] + "), ";
                else
                {
                    if (i == 1) //if timelist3 is empty, pull one NULL place holder
                        OnCYMonthList3 = OnCYMonthList3 + "('Q" + currentindex + "', NULL), ";
                }
            }

            //remove the last comma
            OnCYMonthList1 = OnCYMonthList1.Remove(OnCYMonthList1.Length - 2);
            OnCYMonthList2 = OnCYMonthList2.Remove(OnCYMonthList2.Length - 2);
            OnCYMonthList3 = OnCYMonthList3.Remove(OnCYMonthList3.Length - 2);

            string locationFilter = "";
            if (LocationInId == 0)
            {
                //no filter
            }
            else if (LocationInId < 0)
            { //region
                locationFilter = " and RegionId = '" + LocationInId.ToString() + "' ";
            }
            else if (LocationInId < 100)
            { //state
                locationFilter = " and StateId = '" + LocationInId.ToString() + "' ";
            }
            else
            { //Agency
                locationFilter =" and AgencyId = '" + LocationIn.Replace(",", "")+ "' ";
            }

            string sql_ForCYMonthList1 = sql_ForCYMonthList.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString());
            string sql_ForCYMonthList2 = sql_ForCYMonthList.Replace("$FiscalYear$", reportTimePFY.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString());
            string sql_ForCYMonthList3 = sql_ForCYMonthList.Replace("$FiscalYear$", reportTimePPFY.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString());

            string forCYMonthList1 = GetForCYMonthList(sql_ForCYMonthList1);
            string forCYMonthList2 = GetForCYMonthList(sql_ForCYMonthList2);
            string forCYMonthList3 = GetForCYMonthList(sql_ForCYMonthList3);
           

            sql_GetCellValueAgencies = sql_GetCellValueAgencies.Replace("$LocationFilter$",locationFilter).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonthList1$", forCYMonthList1).Replace("$ForCYMonthList2$", forCYMonthList2).Replace("$ForCYMonthList3$", forCYMonthList3).Replace("$TimeList1$", OnCYMonthList1).Replace("$TimeList2$", OnCYMonthList2).Replace("$TimeList3$", OnCYMonthList3);
            sql_GetEstimationCodeAgencies = sql_GetEstimationCodeAgencies.Replace("$LocationFilter$", locationFilter).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonthList1$", forCYMonthList1).Replace("$ForCYMonthList2$", forCYMonthList2).Replace("$ForCYMonthList3$", forCYMonthList3).Replace("$TimeList1$", OnCYMonthList1).Replace("$TimeList2$", OnCYMonthList2).Replace("$TimeList3$", OnCYMonthList3);


            sql_FYTotal1 = sql_GetCellFYTotalAgency.Replace("$LocationFilter$", locationFilter).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonthList$", forCYMonthList1);
            sql_FYTotal2 = sql_GetCellFYTotalAgency.Replace("$LocationFilter$", locationFilter).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonthList$", forCYMonthList2);
            sql_FYTotal3 = sql_GetCellFYTotalAgency.Replace("$LocationFilter$", locationFilter).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonthList$", forCYMonthList3);

            //sql_GetCodeFYTotalAgency = sql_GetCodeFYTotalAgency.Replace("$FiscalYear$", reportTime.ToString()).Replace("$CutOffCYMonth$", cutoffCYMonth.ToString()).Replace("$PartitionId$", partitionId.ToString()).Replace("$ElementId$", ElementId.ToString()).Replace("$ForCYMonths$", forCYMonthList);



        }

        protected string GetLocationName()
        {
            string result = "";
            reportLocationId = LocationIn.Replace(",", "");
            LocationInId = Int64.Parse(reportLocationId);
            if (LocationInId <= 100)
            {//US, State, Region
                int locationid = Int32.Parse(reportLocationId);
                result = lookup.GetName(locationid);
            }
            else
            {//agency
                result = reportLocationId +" "+lookup.GetName(reportLocationId);
            }
            return result;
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
            else
                result = "-1";
            return result;
        }

        protected void getAggregationType()
        {
            string sql = "select AggregateMethod from D2I..TElement Where ElementId ='+" + this.ElementList + "'";
            this.AggretationMethod = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql).ToString();

        }
        protected void GetTimeList2()
        {
            // get the OnCYMonthList for all the three Fiscal Years
            this.ElementList = ElementList.Replace(",", "").Replace("::", "");
            ElementId = Int32.Parse(ElementList);
            partitionId = ElementId / 1000;


            reportTime = Int32.Parse(TimeIn.Replace(",", ""));
            reportTimePFY = reportTime - 1;
            reportTimePPFY = reportTime - 2;

            string startFiscalYear = reportTime.ToString();
            string previousFiscalYear = reportTimePFY.ToString();
            string secondprevousFiscalYear = reportTimePPFY.ToString();

            string sql_CYMonthRange = @"select distinct CYMonthStart, CYMonthEnd, FrequencyId,Description from  
  D2I..TProgram_Form T1 
  inner join D2I..TProgram_FormMultiGrant T2 
  on T1.FormId =T2.FormId and T1.ProgramId=T2.ProgramId and T2.PartitionId='" + partitionId.ToString() + @"'  
  inner join D2I..TProgram_Form_Frequency T3 
  on T1.FormId =T3.FormId and T1.ProgramId=T3.ProgramId 
  left join D2I..TCYMonth T4 
  on T4.CYMonth = T1.CYMonthStart ";
            DataSet ds_PFmeta = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_CYMonthRange);

            if (ds_PFmeta.Tables[0].Rows.Count > 0)
            {
                startdate = Int32.Parse(ds_PFmeta.Tables[0].Rows[0][0].ToString());
                enddate = Int32.Parse(ds_PFmeta.Tables[0].Rows[0][1].ToString());
                submissionFrequency = ds_PFmeta.Tables[0].Rows[0][2].ToString();
                startdatedescription = ds_PFmeta.Tables[0].Rows[0][3].ToString();
            }
            else
            {
                return;
            }


            string sql_timelist="", sql_timelist2="", sql_timelist3  = "";
            if (this.DataBaseName.ToUpper() == "ANALYSIS")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S1..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
                sql_timelist2 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + previousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                                + " and OnCYMonth <= (select max(OnCYMonth) from S1..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + previousFiscalYear + "' and SubmissionId >0) ";
                sql_timelist3 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + secondprevousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                                + " and OnCYMonth <= (select max(OnCYMonth) from S1..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + secondprevousFiscalYear + "' and SubmissionId >0) ";
            }
            else if (this.DataBaseName.ToUpper() == "PRELOAD")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
                sql_timelist2 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + previousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + previousFiscalYear + "' and SubmissionId >0) ";
                sql_timelist3 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + secondprevousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + secondprevousFiscalYear + "' and SubmissionId >0) ";
            }
            else if (this.DataBaseName.ToUpper() == "YEAREND")
            {//add more timelist
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) "
                                + " UNION select distinct OnCYMonth from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0 " + " and CYMonth<= " + cutoffCYMonth;
                sql_timelist2 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + previousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + previousFiscalYear + "' and SubmissionId >0) "
                                + " UNION select distinct OnCYMonth from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + previousFiscalYear + "' and SubmissionId >0 " + " and CYMonth<= " + cutoffCYMonth;
                sql_timelist3 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + secondprevousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + secondprevousFiscalYear + "' and SubmissionId >0) "
                                + " UNION select distinct OnCYMonth from S2..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + secondprevousFiscalYear + "' and SubmissionId >0 " + " and CYMonth<= " + cutoffCYMonth;

            }
            else if (this.DataBaseName.ToUpper() == "PUBLIC")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S3..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
                sql_timelist2 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + previousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S3..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + previousFiscalYear + "' and SubmissionId >0) ";
                sql_timelist3 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + secondprevousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                                + " and OnCYMonth <= (select max(OnCYMonth) from S3..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + secondprevousFiscalYear + "' and SubmissionId >0) ";

            }
            else if (this.DataBaseName.ToUpper() == "GREENSHEETS")
            {
                sql_timelist = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + startFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S4..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + startFiscalYear + "' and SubmissionId >0) ";
                sql_timelist2 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + previousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                + " and OnCYMonth <= (select max(OnCYMonth) from S4..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + previousFiscalYear + "' and SubmissionId >0) ";
                sql_timelist3 = "select distinct OnCYMonth from D2I..TProgram_formMultiGrant where FiscalYear ='" + secondprevousFiscalYear + "' and PartitionId = '" + partitionId.ToString() + "' and ForCYMonth<= " + cutoffCYMonth
                                                + " and OnCYMonth <= (select max(OnCYMonth) from S4..TMeasure999 where ElementId like '" + partitionId.ToString() + "___' and FiscalYear='" + secondprevousFiscalYear + "' and SubmissionId >0) ";

            }

            

            StringBuilder timeliststring = new StringBuilder();
            StringBuilder timeliststring2 = new StringBuilder();
            StringBuilder timeliststring3 = new StringBuilder();

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_timelist);
            DataSet ds2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_timelist2);
            DataSet ds3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_timelist3);

            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                timeliststring.Append(ds.Tables[0].Rows[i][0]).Append(",");
            }
            for (int i = 0; i < ds2.Tables[0].Rows.Count; i++)
            {
                timeliststring2.Append(ds2.Tables[0].Rows[i][0]).Append(",");
            }
            for (int i = 0; i < ds3.Tables[0].Rows.Count; i++)
            {
                timeliststring3.Append(ds3.Tables[0].Rows[i][0]).Append(",");
            }

            this.TimeList = timeliststring.ToString();
            if (this.TimeList.Length > 0)
                this.TimeList = this.TimeList.Remove(this.TimeList.Length - 1);//remove the last comma

            this.TimeList2 = timeliststring2.ToString();
            if (this.TimeList2.Length > 0)
                this.TimeList2 = this.TimeList2.Remove(this.TimeList2.Length - 1);//remove the last comma

            this.TimeList3 = timeliststring3.ToString();
            if (this.TimeList3.Length > 0)
                this.TimeList3 = this.TimeList3.Remove(this.TimeList3.Length - 1);//remove the last comma



        }

        protected override void GetLocationList()
        {

        }

        protected override void GetTimeList()
        {

        }

    }
}