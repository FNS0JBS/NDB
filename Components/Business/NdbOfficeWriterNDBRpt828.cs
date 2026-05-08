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

//CR2144 new form 828 Canned Report 
namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBRpt828:NdbOfficeWriterReport
    {
        string year;
        //define the selected time range Starting ForCYMonth and Ending ForCYMonth
        protected int EndForCyMonth;
        protected int StartForCYMonth;
        

        public NdbOfficeWriterNDBRpt828()
        {
            this.ReportName = "NDBRpt828";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Rpt828.xlsx";
            //get Ending ForCYMonth
            string strEndForCYMonth = EndForCyMonth.ToString();
           //get Starting ForCYMonth
            string strStartForCYMonth = StartForCYMonth.ToString();
            string strSqlDataTextRowCount = string.Empty;
            //define the query to retrieve StateID, SFA ID, SFA Name, Elementary – Most Frequently Charged Paid Lunch, 
            //Middle/Junior – Most Frequently Charged Paid Lunch,High – Most Frequently Charged Paid Lunch
            //CR 2696
            //StringBuilder sqlDataTextRowCount = new StringBuilder(@"select N11,N12,N13,N14,N15,A.SubmissionID, A.RowIdentifier,TR.RegionId, TSA.Shortname, TS.AgencyId
            //                                                    from 
            //                                                    (
            //                                                    SELECT SubmissionID,RowIdentifier, N11,N12,N13,N14,N15
            //                                                                                            FROM
            //                                                    (
            //                                                    select SubmissionId, RowIdentifier, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid
            //                                                                                            ,CellValue
            //                                                                                            from TSubmissionDataTextRow828
            //                                                                                            where SubmissionId in 
            //                                                                                                    (select TSFA.SubmissionID
            //                                                                                                    from 
            //                                                                                                            ( select SubmissionID, ForCyMonth,AgencyID,
            //                                                                                                                    case 
            //                                                                                                                    when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
            //                                                                                                                    else (ONCYMONTH*10 + REVISION) end as weight
            //                                                                                                                    from TSubmission828
            //                                                                                                                        where ForCYMonth between $StartForCYMonth$ and $EndForCYMonth$ and statusID='P'
            //                                                                                                                )  TSFA
            //                                                                                                                inner join
            //                                                                                                                (
            //                                                                                                                        select  AgencyID, forCYmonth, MAX(weight) as weight
            //                                                                                                                        from 
            //                                                                                                                        (
            //                                                                                                                        select SubmissionID,forcymonth, AgencyID,
            //                                                                                                                        case 
            //                                                                                                                            when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
            //                                                                                                                            else (ONCYMONTH*10 + REVISION) end as weight
            //                                                                                                                        from TSubmission828
            //                                                                                                                        where ForCYMonth between $StartForCYMonth$ and $EndForCYMonth$ and statusID='P'
            //                                                                                                                        ) as A
            //                                                                                                                            group by AgencyID, forCymonth
            //                                                                                                                            ) as B
            //                                                                                                                            on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth between $StartForCYMonth$ and $EndForCYMonth$
            //                                                                                                    )

            //                                                                                            )
            //                                                                                                AS SourceTable
            //                                                                                                PIVOT
            //                                                                                            (min(cellvalue) for formcellid In( N11,N12,N13,N14,N15)) AS PivotTable
            //                                                            ) as A
            //                                                            Inner join TSubmission828 TS
            //                                                      on TS.SubmissionId=A.SubmissionId 
            //                                                      inner join TAgency TA
            //                                                      on TA.AgencyId=TS.AgencyId 
            //                                                      inner join TState TSA
            //                                                      on TA.StateId =TSA.StateId 
            //                                                      inner join TRegion TR
            //                                                      on TR.RegionId=TSA.RegionId 
            //                                                      order by TR.RegionId, TSA.Shortname, TS.AgencyId,TS.SubmissionId, RowIdentifier
            //                          ");

            StringBuilder sqlDataTextRowCount = new StringBuilder(@"select N11,N12,N13,N14,N15,A.SubmissionID, A.RowIdentifier,TR.RegionId, TSA.Shortname, TS.AgencyId, TR.Shortname
                                                                from 
                                                                (
                                                                SELECT SubmissionID,RowIdentifier, N11,N12,N13,N14,N15
                                                                                                        FROM
                                                                (
                                                                select SubmissionId, RowIdentifier, 'N'+ replace(Substring(FormcellId,11,LEN(formcellid)-10),'.','') as Formcellid
                                                                                                        ,CellValue
                                                                                                        from TSubmissionDataTextRow828
                                                                                                        where SubmissionId in 
                                                                                                                (select TSFA.SubmissionID
                                                                                                                from 
                                                                                                                        ( select SubmissionID, ForCyMonth,AgencyID,
                                                                                                                                case 
                                                                                                                                when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                                                                                else (ONCYMONTH*10 + REVISION) end as weight
                                                                                                                                from TSubmission828
                                                                                                                                    where ForCYMonth between $StartForCYMonth$ and $EndForCYMonth$ and statusID='P'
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
                                                                                                                                    from TSubmission828
                                                                                                                                    where ForCYMonth between $StartForCYMonth$ and $EndForCYMonth$ and statusID='P'
                                                                                                                                    ) as A
                                                                                                                                        group by AgencyID, forCymonth
                                                                                                                                        ) as B
                                                                                                                                        on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth between $StartForCYMonth$ and $EndForCYMonth$
                                                                                                                )

                                                                                                        )
                                                                                                            AS SourceTable
                                                                                                            PIVOT
                                                                                                        (min(cellvalue) for formcellid In( N11,N12,N13,N14,N15)) AS PivotTable
                                                                        ) as A
                                                                        Inner join TSubmission828 TS
		                                                                on TS.SubmissionId=A.SubmissionId 
		                                                                inner join TAgency TA
		                                                                on TA.AgencyId=TS.AgencyId 
		                                                                inner join TState TSA
		                                                                on TA.StateId =TSA.StateId 
		                                                                inner join TRegion TR
		                                                                on TR.RegionId=TSA.RegionId 
		                                                                order by TR.RegionId, TSA.Shortname, TS.AgencyId,TS.SubmissionId, RowIdentifier
                                      ");

            sqlDataTextRowCount.Replace("$EndForCYMonth$", strEndForCYMonth);
                sqlDataTextRowCount.Replace("$StartForCYMonth$", strStartForCYMonth);

                strSqlDataTextRowCount = sqlDataTextRowCount.ToString();  
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strSqlDataTextRowCount);
            xlt.Open(templatePath);
            //Binding the value to FiscalYear 
            xlt.BindCellData("Fiscal Year " + year, "FiscalYear", xlt.CreateDataBindingProperties());
            //Binding the values to Rpt828
            xlt.BindData(dsDataTextRow, "Rpt828", xlt.CreateDataBindingProperties());
            xlt.PreserveStrings = true;
            return xlt;
        }
        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            //get the selected year
            year = timeIn[0].Substring(0, 4);
            //get Ending forCymonth
            EndForCyMonth  = Convert.ToInt32(year) * 100 + 9;
            //get Starting forCYMonth
            StartForCYMonth=(Convert.ToInt32(year)-1)*100+10;
        }

        protected override void GetLocationList()
        {

        }
    }
}