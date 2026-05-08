using System;
using System.Collections.Generic;
using System.Linq;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Data;
using System.Web.Script.Serialization;

namespace Ndb8.Web.Ndb
{
    public class DropdownOption
    {
        public string text { get; set; }
        public string value { get; set; }
        public string attr1 { get; set; }  //placeholder for attribute, in MG report - this is to say if this quarter has data.

        public DropdownOption(string text, string value)
        {
            this.text = text;
            this.value = value;
        }
    }


    public partial class AjaxRequest : System.Web.UI.Page
    {

        protected void Page_Load(object sender, EventArgs e)
        {

            string action = "";
            string response = "";

            if (Request.Params["action"] != null)
            {
                action = Request.Params["action"].ToString().Trim();
            }

            switch (action)
            {
                case "GetMGProgramYearList":
                    string timeId = Request.Params["timeId"].ToString();
                    string elementId = Request.Params["elementId"].ToString();
                    string databasename = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString().ToUpper();

                    response = GetMGProgramYearList(timeId.TrimEnd(','), elementId.TrimEnd(','), databasename);
                    break;

            }

            Response.Clear();
            Response.Write(response);

        }


        //Not all quarters have data -- list all the quarters but highlight the one with data.
        //need to take database into consideration -- different database has different cutoff time.
        public string GetMGProgramYearList(string timeId, string elementId, string databasename)
        {
            timeId = timeId.TrimEnd(',');
            elementId = elementId.TrimEnd(',');    
            List<DropdownOption> ddl = new List<DropdownOption>();

            int partitionId = Convert.ToInt32(elementId.Split(',')[0].Trim()) / 1000;

            //we use TCYMonth from FPRS because the same table in NDB only extends two more years for data loading purpose, and can't be used for multiple grant years here.
            string query = @"Select A.CYQuarter, case when B.CYQuarter is null then 0 else 1 end HasData
from (
	
select (Convert(varchar(4),FiscalYear)+'Q'+Convert(char,FiscalQuarter)) as CYQuarter 
from FPRS..TCYMonth 
where CalendarMonth%3 = 0 
and FiscalYear between $fiscalYear$ and ($fiscalYear$ - 1 +
(
	select PF.NumberOfGrantYear 
    from TProgram_Form PF 
    inner join TProgram_Form_Frequency PFF on PF.ProgramID = PFF.ProgramId and PF.FormId = PFF.FormId
    inner join (
    select top 1 formId,programId from  [dbo].[TProgram_formMultiGrant] where partitionId = $partitionId$
    ) X on PF.ProgramID = X.ProgramId and PF.FormId = X.FormId and ($fiscalYear$*100+9) between PF.CYMonthStart and PF.CYMonthEnd
)))A 
left join
(
	select (Convert(varchar(4),FiscalYear)+'Q'+Convert(char,FiscalQuarter)) as CYQuarter 
	from FPRS..TCYMonth C 
	inner join (
	select distinct OnCYMonth from $DB$..TMeasure999 where elementId in ($elementList$) and fiscalYear = $fiscalYear$
	and CYMonth <= (Select CYMonthEnd from TNdbDatabase where NdbDatabaseId = '$NdbDataBaseId$')
	-- cutoff oncymonth until current date unless it's year end
	and ('$NdbDataBaseId$' = 'YEAREND' or OnCYMonth <= (DATEPART(YEAR,d2i.dbo.FGetEasternTime())*100 + DATEPART(MONTH,d2i.dbo.FGetEasternTime())))
    -- exclude the records which are for internal use (de-accumulation of missing cells)
    and SubmissionId > 0
    ) X on C.CYMonth = X.OnCYMonth

)B on A.CYQuarter = B.CYQuarter";

            string database = databasename == NdbConstant.DB_PUBLIC ? "S3" : databasename == NdbConstant.DB_PRELOAD ? "S2" : databasename == NdbConstant.DB_ANALYSIS ? "S1" : databasename == NdbConstant.DB_YEAREND ? "S2" : databasename == NdbConstant.DB_GREENSHEETS ? "S4" : "S1";

            query = query.Replace("$fiscalYear$", timeId.Substring(0, 4)).Replace("$partitionId$", partitionId.ToString()).Replace("$elementList$", elementId).Replace("$NdbDataBaseId$", databasename).Replace("$DB$", database);

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, query);

            if (ds.Tables[0] != null && ds.Tables[0].Rows.Count > 0)
            {
                for(int i = 0; i < ds.Tables[0].Rows.Count; i++)
                {
                    DropdownOption option = new DropdownOption(ds.Tables[0].Rows[i][0].ToString(), ds.Tables[0].Rows[i][0].ToString());
                    option.attr1 = ds.Tables[0].Rows[i][1].ToString();
                    ddl.Add(option);
                }
            }

            var serializer = new JavaScriptSerializer();
            string json = serializer.Serialize(ddl);


            return json;
        }
    }
}