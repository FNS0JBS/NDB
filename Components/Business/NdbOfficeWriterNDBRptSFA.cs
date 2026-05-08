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
    public class NdbOfficeWriterNDBRptSFA:NdbOfficeWriterReport
    {
        string year;
        protected int quarter;
        protected int CyMonth;
        

        public NdbOfficeWriterNDBRptSFA()
        {
            this.ReportName = "NDBRptSFA";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/RptSFA.xlsx";
            string strForCYMonth = CyMonth.ToString();
            string strSqlDataTextRowCount = string.Empty;
            string strSqlDataRow = string.Empty;
            string location = this.LocationIn.Split(new Char[] { ',' })[0];





            StringBuilder sqlDataTextRowCount = new StringBuilder(@"If exists(Select  1 from tempdb..sysobjects where name='#TSFAReport')
			                                                         drop table #TSFAReport

			                                                        Create Table #TSFAReport(CountNumber int IDENTITY(1,1), AgencyID varchar(10),SubmissionId decimal(14,0),RowIdentifier varchar(30),N11 varchar(2000),
                                                                     N12 varchar(2000),N13 varchar(2000),N14 varchar(2000), N15 varchar(2000),N16 varchar(2000)) 
			                                                          Insert into #TSFAReport(AgencyID,SubmissionId,RowIdentifier,N11,N12,N13,N14,N15,N16) 
                                                                        SELECT AgencyID, SubmissionID,RowIdentifier, N11,N12,N13,N14, N15, N16     
                                                                        FROM
                                                                        (select TR.RegionId, TS.Shortname, TSDTR.SubmissionId, C.AgencyId, RowIdentifier,'N'+ replace(Substring(FormcellId,LEN(FormcellId)-2,3),'.','') as Formcellid,CellValue
                                                                        from TSubmissionDataTextRowSFA TSDTR
                                                                        inner join 
                                                                         (select TSFA.SubmissionID, TSFA.AgencyID
                                                                            from 
                                                                                  ( select SubmissionID, ForCyMonth,AgencyID,
                                                                                            case 
                                                                                            when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) 
                                                                                            else (ONCYMONTH*10 + REVISION) end as weight
                                                                                            from TSubmissionSFA
                                                                                            where ForCYMonth=$ForCYMonth$ and statusID='P'
                    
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
                                                                                                from TSubmissionSFA
                                                                                                where ForCYMonth=$ForCYMonth$ and statusID='P'
                        
                                                                                                ) as A
                                                                                                    group by AgencyID, forCymonth
                                                                                                    ) as B
                                                                                                    on TSFA.AgencyId=B.AgencyId and TSFA.ForCYMonth=B.ForCYMonth and TSFA.weight=B.weight and TSFA.ForCYMonth=$ForCYMonth$
                           
                                                                            ) as C
    
                                                                           on TSDTR.SubmissionId=C.SubmissionId
                                                                            inner join TAgency TA
                                                                            on c.AgencyId=TA.AgencyId 
                                                                        inner join TState TS 
                                                                        on TS.StateId=TA.StateId 
                                                                        inner join TRegion TR
                                                                        on TS.RegionId=TR.RegionId 
                                                                        )
                                                                        AS SourceTable
                                                                        PIVOT
                                                                        (min(cellvalue) for formcellid In(N11,N12,N13,N14, N15, N16)) AS PivotTable
                                                                        order by RegionID, ShortName, AgencyID, SubmissionID,RowIdentifier

                                                                 select CountNumber,AgencyID,SubmissionId,RowIdentifier,N11,convert(varchar(2000),N12),N13,N14,N15,N16
                                                                 from #TSFAReport
                                                                  order by CountNumber
                                                                 ");

                sqlDataTextRowCount.Replace("$ForCYMonth$", strForCYMonth);

                strSqlDataTextRowCount = sqlDataTextRowCount.ToString();
               
           

            string strMonth = string.Empty;
            string strYear = string.Empty;
            string strQuarter = string.Empty;
            string strPreSecMonth = string.Empty;
            string strPreThrdMonth = string.Empty;
            switch (strForCYMonth.Substring(4, 2))
            {
                case "03":
                    strMonth = "March";
                    strPreSecMonth = "February";
                    strPreThrdMonth = "January";
                    strYear = strForCYMonth.Substring(0, 4);
                    strQuarter = "Quarter 2";
                    break;
                case "06":
                    strMonth = "June";
                    strPreSecMonth = "May";
                    strPreThrdMonth = "April";
                    strYear = strForCYMonth.Substring(0, 4);
                    strQuarter = "Quarter 3";
                    break;
                case "09":
                    strMonth = "September";
                    strPreSecMonth = "August";
                    strPreThrdMonth = "July";
                    strYear = strForCYMonth.Substring(0, 4);
                    strQuarter = "Quarter 4";
                    break;
                case "12":
                    strMonth = "December";
                    strPreSecMonth = "November";
                    strPreThrdMonth = "October";
                    strYear = (Convert.ToInt32(strForCYMonth.Substring(0, 4)) + 1).ToString();
                    strQuarter = "Quarter 1";
                    break;

            }
           

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            DataSet dsDataTextRow = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, strSqlDataTextRowCount);
            Workbook wb = xla.Open(templatePath);
            Worksheet ws = wb.Worksheets[0];
            ws.Cells[0, 0].Value = "Quarterly Report for SFA Certification ( " + strQuarter + " )";
            ws.Cells[1, 5].Value = "Certified (Y/N/O) " + strPreThrdMonth;
            ws.Cells[1, 6].Value = "Certified (Y/N/O) " + strPreSecMonth;
            ws.Cells[1, 7].Value = "Certified (Y/N/O) " + strMonth;
            xlt.Open(xla, wb);
            xlt.BindData(dsDataTextRow, "RptSFA", xlt.CreateDataBindingProperties());
            xlt.PreserveStrings = true;
            return xlt;
        }
        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            this.TimeList = timeIn[0].ToString();
            year = timeIn[0].Substring(0, 4);
            //chose Quarter
             quarter = Convert.ToInt32(this.TimeList.Substring(5, 1));
            //get beginCYmonth and endCYmonth for Quarter 1
             if (quarter == 1)
              {
                    CyMonth = (Convert.ToInt32(year) - 1) * 100 + 12;
                }
                //get beginCYmonth and endCYmonth for Quarter 2
                else if (quarter == 2)
                {
                    CyMonth = (Convert.ToInt32(year) * 100 + 3);
                }
                //get beginCYmonth and endCYmonth for Quarter 3
                else if (quarter == 3)
                {
                   CyMonth = (Convert.ToInt32(year) * 100 + 6);
                }
                //get beginCYmonth and endCYmonth for Quarter 4
                else if (quarter == 4)
                {
                    CyMonth = (Convert.ToInt32(year) * 100 + 9);
                }

        }

        protected override void GetLocationList()
        {

        }
    }
}