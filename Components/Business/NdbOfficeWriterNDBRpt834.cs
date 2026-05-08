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

//CR2007

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRpt834:NdbOfficeWriterReport
    {
        //define selected year and forCYMonth
        string year;
        protected int CyMonth;
        protected int EndForCYMonth;
        protected int BeginForCYMonth;
        

        public NdbOfficeWriterNDBRpt834()
        {
            this.ReportName = "NDBRpt834";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Rpt834.xlsx";
            string strForCYMonth = CyMonth.ToString();
            string strSqlDataTextRowCount = string.Empty;
            string strRemarkRowCount = string.Empty;

            //define a query to retrieve the required information in Form 834 Report
            StringBuilder sqlDataTextRowCount = new StringBuilder(@"select min(name) as Name,

Sum(N2)
as N2, 
Sum(N3)
as N3
from 
(
select TS.name, A.N2, A.N3, TA.AgencyID, TA.Shortname,TSU.forCYmonth, TS.RegionID, TS.StateID
                                                                    from TSubmission834 TSU
                                                                    inner join  
                                                                    (                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          
                                                                    SELECT SubmissionID,N2,N3
                                                                    FROM
                                                                    (
                                                                    select SubmissionId, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                                                    from TSubmissionData834
                                                                    where SubmissionId in 
                                                                    (
                                                                    select TSFA.SubmissionID
                                                                    from 
                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                                                    case 
	                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                                                    from TSubmission834
		                                                                    where ForCYMonth=$ForCYMonth$ and StatusID='P' and ProgramId='CN'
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
                                                                            from TSubmission834
                                                                            where ForCYMonth=$ForCYMonth$ and StatusID='P' and programid='CN'
                                                                            ) as A
                                                                                group by AgencyID, forCymonth
                                                                                ) as B
                                                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$ForCYMonth$
	                                                                    ) 
	
                                                                        ) AS SourceTable 
                                                                    PIVOT
                                                                    (min(cellvalue) for formcellid In(N2, N3)) AS PivotTable
                                                                    ) A
                                                                    on TSu.SubmissionId=A.SubmissionId 
                                                                    inner join TAgency TA 
                                                                    on TA.AgencyID=TSu.AgencyId 
                                                                    inner join TState TS
                                                                    on TS.StateId=TA.StateId 

Union all

select TS.name, A.N2, A.N3, TA.AgencyID, TA.Shortname,TSU.forCYmonth,TS.RegionID, TS.StateID
                                                                    from TSubmission834 TSU
                                                                    inner join  
                                                                    (
                                                                    SELECT SubmissionID,N2,N3
                                                                    FROM
                                                                    (
                                                                    select SubmissionId, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid,CellValue
                                                                    from TSubmissionData834
                                                                    where SubmissionId in 
                                                                    (
                                                                    select TSFA.SubmissionID
                                                                    from 
                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
	                                                                    case 
	                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
	                                                                    else (ONCYMONTH*10 + REVISION) end as weight
	                                                                    from TSubmission834
		                                                                    where ForCYMonth=$ForCYMonth$ and StatusID='P' and ProgramId='SNAP-OP'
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
                                                                            from TSubmission834
                                                                            where ForCYMonth=$ForCYMonth$ and StatusID='P' and ProgramId='SNAP-OP'
                                                                            ) as A
                                                                                group by AgencyID, forCymonth
                                                                                ) as B
                                                                                on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$ForCYMonth$
	                                                                    ) 
	
                                                                        ) AS SourceTable 
                                                                    PIVOT
                                                                    (min(cellvalue) for formcellid In(N2, N3)) AS PivotTable
                                                                    ) A
                                                                    on TSu.SubmissionId=A.SubmissionId 
                                                                    inner join TAgency TA 
                                                                    on TA.AgencyID=TSu.AgencyId 
                                                                    inner join TState TS
                                                                    on TS.StateId=TA.StateId 
   ) A

   group by forcymonth,RegionID, StateID
   order by forcymonth,RegionID, StateID

 ");
           
            sqlDataTextRowCount.Replace("$ForCYMonth$", strForCYMonth);

            strSqlDataTextRowCount = sqlDataTextRowCount.ToString();

            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strSqlDataTextRowCount);


            StringBuilder sqlRemarkRowCount = new StringBuilder(@"select TR.RegionID, TS.StateId,TS.name, TA.AgencyID,TSU.Note,TR.Name,TSU.Forcymonth, TSU.Revision,TSU.Programid
                                                                  from TSubmission834 TSU
                                                                  inner join TAgency  TA
                                                                  on TA.AgencyId=TSU.AgencyId 
                                                                  inner join TState TS 
                                                                  on TS.StateId=TA.StateId 
                                                                  inner join TRegion TR
                                                                  on TS.RegionId=TR.RegionID
                                                                  where ForCYMonth between $BeginForCYMonth$ and $EndForCYMonth$ and TSU.statusid='p' and TSU.note is not null and Len(TSU.note)>0
                                                                  order by RegionID, StateID
                                      ");

            sqlRemarkRowCount.Replace("$BeginForCYMonth$", BeginForCYMonth.ToString());
            sqlRemarkRowCount.Replace("$EndForCYMonth$", EndForCYMonth.ToString());


            strRemarkRowCount = sqlRemarkRowCount.ToString();

            DataSet dsRemarkRow = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strRemarkRowCount);

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
           
            xlt.Open(templatePath);
            //Bind the year value to FiscalYear
            xlt.BindCellData("Fiscal Year " + year, "FiscalYear", xlt.CreateDataBindingProperties());
            //Binding the values to Rpt834
            xlt.BindData(dsDataTextRow, "Rpt834", xlt.CreateDataBindingProperties());
            xlt.BindData(dsRemarkRow, "Rpt834Remark", xlt.CreateDataBindingProperties());
            xlt.PreserveStrings = true;
            return xlt;
        }
        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            //get the selected year and forCYMonth
            year = timeIn[0].Substring(0, 4);
            CyMonth = Convert.ToInt32(year) * 100 + 09;
            BeginForCYMonth = (Convert.ToInt32(year) - 1) * 100 + 10;
            EndForCYMonth = Convert.ToInt32(year) * 100 + 9;

        }

        protected override void GetLocationList()
        {

        }
    }
}