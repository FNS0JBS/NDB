using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;


using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;
using Ndb8.Web;
using System.Text;
using System.Data;
using System.IO;


namespace Ndb8.Web.Ndb
{
    public partial class GetOfficeWriterReport : PageBase
    {

        protected void Page_Load(object sender, System.EventArgs e)
        {
            if (IsSignIn)
            {
                string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
                string reportName = reportId; //TODO: go get the className from Database Here

                //CER1620 Francis add one more parameter to distinguish Word from Excel
                string reportType = (Request.QueryString["t"] == null) ? "" : Request.QueryString["t"];

                try
                {
                    //if (reportName.ToUpper() != "EARSFACT")
                    if (reportType.ToUpper() != "WORD")
                    {
                        DataSet ds = GetReportInfo(reportName);
                        NdbOfficeWriterReport report = null;
                        if (ds.Tables[0].Rows.Count == 0)
                        {
                            report = NdbReportFactory.GetNdbOfficeWriterReport(reportName);
                        }
                        else if (ds.Tables[0].Rows[0].ItemArray.GetValue(2) == DBNull.Value)
                        {
                            report = NdbReportFactory.GetNdbOfficeWriterReport(reportName);
                        }
                        else
                        {
                            if (ds.Tables[0].Rows[0].ItemArray.GetValue(2).ToString().Trim().Length == 0)
                            {
                                report = NdbReportFactory.GetNdbOfficeWriterReport(reportName);

                            }
                            else
                            {
                                string programID = ds.Tables[0].Rows[0].ItemArray.GetValue(0).ToString();
                                string reportClassName = ds.Tables[0].Rows[0].ItemArray.GetValue(2).ToString();
                                report = NdbReportFactory.GetNdbOfficeWriterReport(reportName, reportClassName);
                            }
                        }

                        report.DataBaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();

                       
                        report.ReportName = reportName;

                        if (report.ReportName.ToUpper().Equals("NDBFSPSBPP"))
                        {
                            report.DataBaseName = NdbConstant.DB_PUBLIC;
                        }
                        if (report.ReportName.ToUpper().Equals("NDBFSPSBPR"))
                        {
                            report.DataBaseName = NdbConstant.DB_PRELOAD;
                        }

                        if (report.ReportName.ToUpper().Equals("NDBFSPSBPA"))
                        {
                            report.DataBaseName = NdbConstant.DB_ANALYSIS;
                        }

                        if (report.ReportName.ToUpper().Equals("NDBPRNAP"))
                        {
                            report.DataBaseName = NdbConstant.DB_PUBLIC;

                        }

                        //CR2149

                        if (report.ReportName.ToUpper().Equals("NDBPRNAPA"))
                        {
                            report.DataBaseName = NdbConstant.DB_ANALYSIS;

                        }

                        //CR2156 

                        if (report.ReportName.ToUpper().Equals("NDBPRNAPA1"))
                        {
                            report.DataBaseName = NdbConstant.DB_ANALYSIS;

                        }
                        if (report.ReportName.ToUpper().Equals("NDBPRNAPP1"))
                        {
                            report.DataBaseName = NdbConstant.DB_PUBLIC;

                        }
                        //CR 2509
                        if (report.ReportName.ToUpper().Equals("NDBFSPSBPRPEBTE"))
                        {
                            report.DataBaseName = NdbConstant.DB_PRELOAD;
                        }
                        if (report.ReportName.ToUpper().Equals("NDBFSPSBPRPEBTO"))
                        {
                            report.DataBaseName = NdbConstant.DB_PRELOAD;
                        }

                        report.TimeIn = Session["TimeIn"].ToString();
                        report.LocationIn = Session["LocationIn"].ToString();
                        report.ElementList = Session["ElementList"].ToString();
                        if (Session["ProjectIn"] != null)
                             report.ProjectIn = Session["ProjectIn"].ToString();
                        report.Ratio = Session["RatioIn"].ToString();
                        report.Remark = (Session["RemarkFlag"] == null) ? "" : Session["RemarkFlag"].ToString();
                        report.AdjustedFactor = (Session["AdjustedFactor"] == null) ? "" : Session["AdjustedFactor"].ToString();
                        report.InflatedFactor = (Session["InflatedFactor"] == null) ? "" : Session["InflatedFactor"].ToString();
                        report.FiscalYear = (Session["FiscalYear"] == null) ? "" : Session["FiscalYear"].ToString();
                        report.FiscalQuarter = (Session["FiscalQuarter"] == null) ? "" : Session["FiscalQuarter"].ToString();
                        report.NdbUser = NdbUser;
                        SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate  xlt=report.GenerateWorkBook();
                        xlt.Process();
                        xlt.Save(Page.Response, "out.xlsx", false);                       
                                                                  
                    }
                   
                }
                catch (Exception ex)
                {
                    Page.Response.Write(ex.ToString());
                }
                finally
                {
                    //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp);
                    Response.End();
                }

            }
        }
        //the data for page format
        protected DataSet GetReportInfo(string reportID)
        {
            StringBuilder sql = new StringBuilder(@" 
				SELECT programID,formID,ReportClassName from TReport where reportID='$reportID$'");

            sql.Replace("$reportID$", reportID);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        } 
		
    }
}