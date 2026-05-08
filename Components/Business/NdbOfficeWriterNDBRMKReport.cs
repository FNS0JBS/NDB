using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Data;
using System.Data.SqlClient;

//NdbOfficeWriterNDBRMKReport
//Get Master report for all the Remark Reports


namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRMKReport : NdbOfficeWriterReport
    {
        protected string ReportId; //ex: NDBRMK
        protected string locationId;
        protected string timeId;    //ex: 
        protected string ProgramId; //CR 2514
        protected string FormId;    //ex: 
        protected ExcelApplication xlApp;
        protected Workbook workbook;
        
        protected string baseQuery = @"
select R.ShortName as Region, ST.ShortName as State, ST.StateId, A.AgencyId, A.Name as AgencyName, S.ForCYmonth,S.OnCYmonth, S.Revision,S.SubmissionTypeId,S.Note, C2.Description as NameOfMonth
from $TSubmission$ S
inner join TCYmonth C on S.ForCYMonth = C.CYMonth
inner join TCYmonth C2 on S.OnCYMonth = C2.CYMonth
inner join TSubmissionType T on S.SubmissionTypeId = T.SubmissionTypeId
inner join (
	select AgencyId,ForCYMonth,OnCYmonth, Max(SubmissionTypeWeight*100 + Revision) as MaxRevisionWeight 
	from $TSubmission$ S1
	inner join TSubmissionType T1 on S1.SubmissionTypeId = T1.SubmissionTypeId
	group by AgencyId,ForCYMonth,OnCYmonth

)SMax on S.AgencyId = SMax.AgencyId and S.ForCYMonth = SMax.ForCYMonth and S.OnCYMonth = SMax.OnCYMonth and T.SubmissionTypeWeight = SMax.MaxRevisionWeight/100 and S.Revision = SMax.MaxRevisionWeight%100
inner join TAgency A on S.AgencyId = A.AgencyId
inner join TSTate ST on A.StateID = ST.StateId
inner join TRegion R on ST.RegionID = R.RegionId
where C.FiscalYear = @year";

        
        //Form 425 and Program
        protected string baseQuery425P = @"
select R.ShortName as Region, ST.ShortName as State, ST.StateId, A.AgencyId, A.Name as AgencyName, S.ForCYmonth,S.OnCYmonth, S.Revision,S.SubmissionTypeId,S.Note, C2.Description as NameOfMonth
from $TSubmission$ S
inner join TCYmonth C on S.ForCYMonth = C.CYMonth
inner join TCYmonth C2 on S.OnCYMonth = C2.CYMonth
inner join TSubmissionType T on S.SubmissionTypeId = T.SubmissionTypeId
inner join (
	select AgencyId,ForCYMonth,OnCYmonth, Max(SubmissionTypeWeight*100 + Revision) as MaxRevisionWeight 
	from $TSubmission$ S1
	inner join TSubmissionType T1 on S1.SubmissionTypeId = T1.SubmissionTypeId
	group by AgencyId,ForCYMonth,OnCYmonth

)SMax on S.AgencyId = SMax.AgencyId and S.ForCYMonth = SMax.ForCYMonth and S.OnCYMonth = SMax.OnCYMonth and T.SubmissionTypeWeight = SMax.MaxRevisionWeight/100 and S.Revision = SMax.MaxRevisionWeight%100
inner join TAgency A on S.AgencyId = A.AgencyId
inner join TSTate ST on A.StateID = ST.StateId
inner join TRegion R on ST.RegionID = R.RegionId
where C.FiscalYear = @year";

        //Form 292B
        protected string baseQuery292B = @"
select R.ShortName as Region, ST.ShortName as State, ST.StateId, A.AgencyId, A.Name as AgencyName, S.ForCYmonth,S.OnCYmonth, S.Revision,S.SubmissionTypeId,STT.Note, C2.Description as NameOfMonth
from $TSubmission$ S
LEFT Join (SELECT submissionid, STUFF((SELECT '   ' + REPLACE(bbb.cellvalue, CHAR(13), '') FROM $TSubmissionDataText$ bbb where bbb.SubmissionId= aaa.submissionid and FormCellId like '%_12.1'  FOR XML PATH('')), 1, 2, '') AS Note
  FROM $TSubmissionDataText$ aaa where FormCellId like '%_12.1' group by SubmissionId) STT ON S.SubmissionId = STT.SubmissionId 
inner join TCYmonth C on S.ForCYMonth = C.CYMonth
inner join TCYmonth C2 on S.OnCYMonth = C2.CYMonth
inner join TSubmissionType T on S.SubmissionTypeId = T.SubmissionTypeId
inner join (
	select AgencyId,ForCYMonth,OnCYmonth, Max(SubmissionTypeWeight*100 + Revision) as MaxRevisionWeight 
	from $TSubmission$ S1
	inner join TSubmissionType T1 on S1.SubmissionTypeId = T1.SubmissionTypeId
	group by AgencyId,ForCYMonth,OnCYmonth

)SMax on S.AgencyId = SMax.AgencyId and S.ForCYMonth = SMax.ForCYMonth and S.OnCYMonth = SMax.OnCYMonth and T.SubmissionTypeWeight = SMax.MaxRevisionWeight/100 and S.Revision = SMax.MaxRevisionWeight%100
inner join TAgency A on S.AgencyId = A.AgencyId
inner join TSTate ST on A.StateID = ST.StateId
inner join TRegion R on ST.RegionID = R.RegionId
where C.FiscalYear = @year";

        //Form 388 and Satrting FY 2015
        protected string baseQuery388 = @"
select R.ShortName as Region, ST.ShortName as State, ST.StateId, A.AgencyId, A.Name as AgencyName, S.ForCYmonth,S.OnCYmonth, S.Revision,S.SubmissionTypeId,STT.CellValue Note, C2.Description as NameOfMonth
from $TSubmission$ S
LEFT Join $TSubmissionDataText$ STT on FormCellId like '%5.1' and S.SubmissionId = STT.SubmissionId 
inner join TCYmonth C on S.ForCYMonth = C.CYMonth
inner join TCYmonth C2 on S.OnCYMonth = C2.CYMonth
inner join TSubmissionType T on S.SubmissionTypeId = T.SubmissionTypeId
inner join (
	select AgencyId,ForCYMonth,OnCYmonth, Max(SubmissionTypeWeight*100 + Revision) as MaxRevisionWeight 
	from $TSubmission$ S1
	inner join TSubmissionType T1 on S1.SubmissionTypeId = T1.SubmissionTypeId
	group by AgencyId,ForCYMonth,OnCYmonth

)SMax on S.AgencyId = SMax.AgencyId and S.ForCYMonth = SMax.ForCYMonth and S.OnCYMonth = SMax.OnCYMonth and T.SubmissionTypeWeight = SMax.MaxRevisionWeight/100 and S.Revision = SMax.MaxRevisionWeight%100
inner join TAgency A on S.AgencyId = A.AgencyId
inner join TSTate ST on A.StateID = ST.StateId
inner join TRegion R on ST.RegionID = R.RegionId
where C.FiscalYear = @year";

        //Form 46 and starting FY2015
        protected string baseQuery46 = @"
select R.ShortName as Region, ST.ShortName as State, ST.StateId, A.AgencyId, A.Name as AgencyName, S.ForCYmonth,S.OnCYmonth, S.Revision,S.SubmissionTypeId,STT.CellValue Note, C2.Description as NameOfMonth
from $TSubmission$ S
LEFT Join $TSubmissionDataText$ STT on FormCellId like '%16.1' and S.SubmissionId = STT.SubmissionId 
inner join TCYmonth C on S.ForCYMonth = C.CYMonth
inner join TCYmonth C2 on S.OnCYMonth = C2.CYMonth
inner join TSubmissionType T on S.SubmissionTypeId = T.SubmissionTypeId
inner join (
	select AgencyId,ForCYMonth,OnCYmonth, Max(SubmissionTypeWeight*100 + Revision) as MaxRevisionWeight 
	from $TSubmission$ S1
	inner join TSubmissionType T1 on S1.SubmissionTypeId = T1.SubmissionTypeId
	group by AgencyId,ForCYMonth,OnCYmonth

)SMax on S.AgencyId = SMax.AgencyId and S.ForCYMonth = SMax.ForCYMonth and S.OnCYMonth = SMax.OnCYMonth and T.SubmissionTypeWeight = SMax.MaxRevisionWeight/100 and S.Revision = SMax.MaxRevisionWeight%100
inner join TAgency A on S.AgencyId = A.AgencyId
inner join TSTate ST on A.StateID = ST.StateId
inner join TRegion R on ST.RegionID = R.RegionId
where C.FiscalYear = @year";



        protected List<string> AgencyList = new List<string>(); //list of agencies which has remarks in that year.
        public NdbOfficeWriterNDBRMKReport()
        {
           
         

        }

        protected override void GetTimeList()
        {
            this.TimeList = this.TimeIn.Split(new Char[] { ',' })[0];
        }

        protected override void GetLocationList() {

            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            
        }

        
        //open ExcelApplication in a ExcelTemplat, populate data for each location, save as another ExcelApplication, then return.
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            DataSet dsForm = GetReportInfo(this.ReportName);
            this.TemplateFileName = "RemarksRpt.xlsx";
            this.ProgramId = dsForm.Tables[0].Rows[0].ItemArray.GetValue(0).ToString(); //CR 2514
            this.FormId = dsForm.Tables[0].Rows[0].ItemArray.GetValue(1).ToString();
            this.ReportName= dsForm.Tables[0].Rows[0].ItemArray.GetValue(2).ToString();
            xlApp = GenerateWorkTemplate();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(xlApp, workbook);
            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();

            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;
           
            DataSet reportData = GetAllData();
            reportData.DataSetName = "D";
            xlt.RemoveExtraDataMarkers = true;

            //No data -- for example, chose one state and no data in that state. or new fiscal year, no states submitted yet.
            if (reportData.Tables[0].Rows.Count == 0)
            {
                DataTable dataTable = new DataTable("D");
                dataTable.Columns.Add("NameOfMonth");
                dataTable.Columns.Add("Note");
                xlt.BindData(dataTable, "D", bindingProperties);
                xlt.BindCellData("No data available", "NoData", bindingProperties);
                BindInfo(xlt, bindingProperties, "", "");
                return xlt;
            }

            //starts from the 2nd sheet (template is the 1st sheet) sheet number is 0-based
            for(int i=1; i< workbook.Worksheets.Count; i++)
            {
                string sheetName = workbook.Worksheets[i].Name;
                string locationId = sheetName.Trim();   //by default, it is state code, ex: AL
                string agencyId = "";
                string agencyName = "";
                //if sheet name contains agency id -- means more than 1 agency has data in that state.
                if (sheetName.Length > 2 && sheetName.IndexOf('-') > 0) //ex: AL - 0191501
                {
                    locationId = sheetName.Substring(sheetName.IndexOf('-')+1).Trim();    //get agency Id
                }

                //if only one agency, filter by state, else filter by agency
                DataView reportView = new DataView(reportData.Tables[0], locationId.Length > 2 ? ("AgencyId='"+locationId+"'") : ("State='"+locationId+"'") , "", DataViewRowState.CurrentRows);
                
                bindingProperties.WorksheetName = sheetName;
                if (reportView.Count > 0)
                {
                    agencyId = reportView[0]["AgencyId"].ToString();
                    agencyName = reportView[0]["AgencyName"].ToString();

                    xlt.BindData(reportView, "D", bindingProperties);
                    xlt.BindCellData("", "NoData", bindingProperties);
                }
                

                BindInfo(xlt, bindingProperties, agencyId, agencyName);
                
                
            }


            //adjust height after content populated.
            xlt.Process();
            ExcelApplication application = new ExcelApplication();
            Workbook wbk = application.Open(xlt);
            int startRow = 4; //0-based
            for (int i = 1; i < wbk.Worksheets.Count; i++)
            {
                Area area = wbk.Worksheets[i].CreateAreaOfRows(startRow, 12); //12 months
                for (int j = 0; j < 12; j++)
                {
                    //CR 2660
                    if (wbk.Worksheets[i].Cells["B" + (startRow + 1 + j)].Value is Int64)
                    {
                        area.SetRowHeight(j, 4 * 10 > 409 ? 409 : 4 * 10);
                        continue;
                    }
                    

                    //CR 2679
                    if (wbk.Worksheets[i].Cells["B" + (startRow + 1 + j)].Value is Double)
                    {
                        area.SetRowHeight(j, 4 * 10 > 409 ? 409 : 4 * 10);
                        wbk.Worksheets[i].Cells["B" + (startRow + 1 + j)].Style.NumberFormat = "#,##0.00";
                        continue;
                    }

                    string value = (string)wbk.Worksheets[i].Cells["B" + (startRow + 1 + j)].Value;
                    if (value == null || value == "" || value == "0") continue;
                    //count how many new lines in the cell value
                    string[] all = value.Split(new string[] { "\n" }, StringSplitOptions.None);

                    //max height can not be more than 409.each line is 10pt.add additional 3 line space to accomondate wrap text.
                    area.SetRowHeight(j, (all.Length + 3) * 10 > 409 ? 409 : (all.Length + 3) * 10);

                }

                //I wanted to use this function but it is buggy.
                //wbk.Worksheets[i].GetRowProperties(4).AutoFitHeight();
            }
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt2.Open(application, wbk);
            return xlt2;
            

        }

        
        

        protected virtual DataSet GetAllData()
        {
            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;
            int fYear = Convert.ToInt32(timeId);
            string locCondition = locationId == "0" ? "" : Convert.ToInt64(locationId) < 0 ? (" And R.regionId = " + locationId) : (" And ST.stateId = " + locationId);
            string sql;
            //filter data also by agency list -- only agencies with comments in that year (AgencyList is from generate workbook template)
            //CR 2476 
            if (fYear > 2014 && FormId.Equals("46"))
                sql = baseQuery46.Replace("$TSubmission$", "TSubmission" + this.FormId).Replace("$TSubmissionDataText$", "TSubmissionDataText" + this.FormId) + locCondition + " And A.AgencyId in ('" + String.Join("','", AgencyList) + "') " + " order by State, S.ForCYMonth, S.OnCYMonth";
            else if (fYear > 2014 && FormId.Equals("388"))
                sql = baseQuery388.Replace("$TSubmission$", "TSubmission" + this.FormId).Replace("$TSubmissionDataText$", "TSubmissionDataText" + this.FormId) + locCondition + " And A.AgencyId in ('" + String.Join("','", AgencyList) + "') " + " order by State, S.ForCYMonth, S.OnCYMonth";
            else if (FormId.Equals("292B"))
                sql = baseQuery292B.Replace("$TSubmission$", "TSubmission" + this.FormId).Replace("$TSubmissionDataText$", "TSubmissionDataText" + this.FormId) + locCondition + " And A.AgencyId in ('" + String.Join("','", AgencyList) + "') " + " order by State, S.ForCYMonth, S.OnCYMonth";
            else if (FormId.Equals("425"))  //CR 2514
                sql = baseQuery425P.Replace("$TSubmission$", "TSubmission" + this.FormId) + locCondition + " And A.AgencyId in ('" + String.Join("','", AgencyList) + "') " + " and ProgramId = '" + this.ProgramId + "' order by State, S.ForCYMonth, S.OnCYMonth";
            else
                sql = baseQuery.Replace("$TSubmission$", "TSubmission" + this.FormId) + locCondition + " And A.AgencyId in ('" + String.Join("','", AgencyList) + "') " + " order by State, S.ForCYMonth, S.OnCYMonth";

            //string sql = baseQuery2.Replace("$TSubmission$", "TSubmission" + this.FormId).Replace("$TSubmissionDataText$", "TSubmissionDataText" + this.FormId) + locCondition + " And A.AgencyId in ('" + String.Join("','", AgencyList) + "') " + " order by State, S.ForCYMonth, S.OnCYMonth";

            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter("year", timeId));
        }

        
        
        
        protected virtual void BindInfo(SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt, DataBindingProperties bindingProperties, string agencyId, string agencyName)
        {
            
            xlt.BindCellData(this.TimeIn.Substring(0, 4), "FiscalYear", bindingProperties);
            xlt.BindCellData(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"), "DATE", bindingProperties);
            xlt.BindCellData(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt"), "TIME", bindingProperties);
            xlt.BindCellData("Agency Id: " + agencyId, "AgencyId", bindingProperties);
            xlt.BindCellData("Agency Name: " +agencyName, "AgencyName", bindingProperties);
            //Bind the Title of Report 
            xlt.BindCellData(this.ReportName, "Title", bindingProperties);
            
        }

        
        //create templates for all locations, then do the binding in GenerateWorkBook
        protected virtual ExcelApplication GenerateWorkTemplate()
        {

            xlApp = new ExcelApplication();
            //Create the workbook based on an existing template.
            workbook = xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.TemplateFileName);


            locationId = this.LocationIn.Split(new Char[] { ',' })[0];
            timeId = this.TimeList;
            int fYear = Convert.ToInt32(timeId);
            string locCondition = locationId == "0" ? "" : Convert.ToInt64(locationId) < 0 ? (" And R.regionId = " + locationId) : (" And ST.stateId = " + locationId);
            //string sql = "select distinct State, AgencyId, AgencyName from (" + baseQuery.Replace("$TSubmission$","TSubmission"+this.FormId) + locCondition + " And Len(Note)>0 )X order by State";
            string sql;
            //CR 2476
            if (fYear > 2014 && FormId.Equals("46"))
                sql = "select distinct State, AgencyId, AgencyName from (" + baseQuery46.Replace("$TSubmission$", "TSubmission" + this.FormId).Replace("$TSubmissionDataText$", "TSubmissionDataText" + this.FormId) + locCondition + " And Len(STT.CellValue)>0 )X order by State";
            else if (fYear > 2014 && FormId.Equals("388"))
                sql = "select distinct State, AgencyId, AgencyName from (" + baseQuery388.Replace("$TSubmission$", "TSubmission" + this.FormId).Replace("$TSubmissionDataText$", "TSubmissionDataText" + this.FormId) + locCondition + " And Len(STT.CellValue)>0 )X order by State";
            else if (FormId.Equals("292B"))
                sql = "select distinct State, AgencyId, AgencyName from (" + baseQuery292B.Replace("$TSubmission$", "TSubmission" + this.FormId).Replace("$TSubmissionDataText$", "TSubmissionDataText" + this.FormId) + locCondition + " And Len(STT.Note)>0 )X order by State";
            else if (FormId.Equals("425"))  //CR 2514
                sql = "select distinct State, AgencyId, AgencyName from (" + baseQuery.Replace("$TSubmission$", "TSubmission" + this.FormId) + locCondition + " and ProgramId = '" + this.ProgramId + "' And Len(Note)>0 )X order by State";
            else
                sql = "select distinct State, AgencyId, AgencyName from (" + baseQuery.Replace("$TSubmission$","TSubmission"+this.FormId) + locCondition + " And Len(Note)>0 )X order by State";

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter("year", timeId));
            AgencyList.Clear();    //put agency with data in this list (used in GetAllData query)

            if (ds.Tables[0].Rows.Count == 0) { // no tabs available -- if no comments in that state, then no tab show

                return xlApp;   //return the blank template.
            }

            string currentState = "";
            string currentAgency = "";
            string tabName = "";
            
            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                DataRow dr = ds.Tables[0].Rows[i];
                tabName = dr["State"].ToString();

                //if more than one agency exists in one state, rename previous tab in the same state as "StateCode - AgencyId" ex: "AL - 0191501" 
                if (dr["State"].ToString() == currentState )
                {
                    workbook.Worksheets[i].Name = currentState + " - " + currentAgency;
                    tabName = dr["State"].ToString() + " - " + dr["AgencyId"].ToString();
                }

                workbook.Worksheets.CopySheet(workbook.Worksheets[0], i + 1, tabName);
                
                currentState = dr["State"].ToString();
                currentAgency = dr["AgencyId"].ToString();
                AgencyList.Add(currentAgency);
            }

            workbook.Worksheets[0].Visibility = Worksheet.SheetVisibility.Hidden;
            workbook.Worksheets[1].Select();

            return xlApp;

        }

        protected DataSet GetReportInfo(string reportID)
        {
            StringBuilder sql = new StringBuilder(@" 
				SELECT programId,FormID,Name,Description from TReport where reportID='$reportID$'");
            sql.Replace("$reportID$", reportID);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }



    }
}