/*
 * Ndb.GetReportCriteria
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb/GetReport.aspx.cs 2     6/03/13 3:41p Jshi $
 */

using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;
using System.Configuration;

using SoftArtisans.OfficeWriter.ExcelWriter;
using Aspose.Words;

using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;
using Ndb8.Web;

namespace Ndb8.Web.Ndb {
	
	/// <summary>
	/// Summary description for GetReport.
	/// </summary>
	public partial class GetReport : PageBase {

		protected void Page_Load(object sender, System.EventArgs e) {
			if (IsSignIn) {
				string reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
				string reportName = reportId; //TODO: go get the className from Database Here
				
				//CER1620 Francis add one more parameter to distinguish Word from Excel
				string reportType = (Request.QueryString["t"] == null) ? "" : Request.QueryString["t"]; 


				//NdbReport report = new NdbSC1();
				//CER1620 Francis move the following block to try{}
				/*NdbReport report = NdbReportFactory.GetNdbReport(reportName);
				report.DataBaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
				report.ReportName = reportName;

				if (reportName.ToUpper() != "NPERATE")
				{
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
				}*/


				try {
					//if (reportName.ToUpper() != "EARSFACT")
					if (reportType.ToUpper() != "WORD")
					{
						DataSet ds=GetReportInfo(reportName);
						NdbReport report=null;						
						if (ds.Tables[0].Rows.Count==0)
						{
							report = NdbReportFactory.GetNdbReport(reportName);							
						}
						else if (ds.Tables[0].Rows[0].ItemArray.GetValue(2)==DBNull.Value)
						{
                           report = NdbReportFactory.GetNdbReport(reportName);							
						}
						else 
						{
							if(ds.Tables[0].Rows[0].ItemArray.GetValue(2).ToString().Trim().Length==0)
							{
								report = NdbReportFactory.GetNdbReport(reportName);
							    
							}
							else 
							{                                
								string programID=ds.Tables[0].Rows[0].ItemArray.GetValue(0).ToString();
								string reportClassName=ds.Tables[0].Rows[0].ItemArray.GetValue(2).ToString();							
								report=NdbReportFactory.GetNdbReport(reportName,reportClassName);																	                                
							}
						}
					
						report.DataBaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
                        //CR 2198 added lines of code to change database to PRELOAD if report is KDALLADMIN or SF6KDADMIN
                        if ((reportName.Trim() == "KDALLADMIN") || (reportName.Trim() == "SF6KDADMIN")) 
                        {
                            report.DataBaseName = "PRELOAD";
                            Session["databaseName"] = "PRELOAD";
                        }

						report.ReportName = reportName;
						if(report.ReportName.ToUpper().Equals("FSPSBPS"))
						{
							report.DataBaseName=NdbConstant.DB_PUBLIC;
						}
                        if (report.ReportName.ToUpper().Equals("FSPSBRS"))
                        {
                            report.DataBaseName = NdbConstant.DB_PRELOAD;
                        }
                        if (report.ReportName.ToUpper().Equals("KD2BPR"))
                        {
                            report.DataBaseName = NdbConstant.DB_PRELOAD;
                            Session["LocationIn"] = 43;
                        }
                        if (report.ReportName.ToUpper().Equals("KD2BPB"))
                        {
                            report.DataBaseName = NdbConstant.DB_PUBLIC;
                            Session["LocationIn"] = 43;
                        }
                        if (reportName.ToUpper() != "NPERATE")
						{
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
						}
						SAExcelApplication xlApp = report.GenerateWorkBook();
						if (report.DataBaseName == NdbConstant.DB_ANALYSIS) 
						{

							//						if (!reportName.Equals("FSPA019R2") && !reportName.Equals("Rate")&& !reportName.Equals("SMI")){
                            if (!reportName.Equals("SNAP-R19") && !reportName.Equals("Rate") && !reportName.Equals("SMI") && !reportName.Equals("SNAP22R1") && !reportName.ToUpper().Equals("SNAPWEBTAB") && !reportName.ToUpper().Equals("SNAPKD1P") && !reportName.ToUpper().Equals("SNAPKD1A") && !reportName.ToUpper().Equals("CSFPWEBTAB") && !reportName.ToUpper().Equals("FDPIWEBTAB") && !reportName.ToUpper().Equals("TEFAWEBTAB"))
							{
								SAWorksheet sheet = xlApp.Worksheets[1];
								sheet.PageSetup.LeftHeader  = "&9&B&I&UInternal Use Only. Not Authorized For Release.&U&I&B";
								sheet.PageSetup.HeaderMargin = 0.25;
							}

							//CER 1592 MAbuAmara. Added because xlApp.worksheets[1] is hidden
							if (reportName.Equals("SNAPR22R1"))
							{
								SAWorksheet sheet = xlApp.Worksheets[2];
								sheet.PageSetup.LeftHeader  = "&9&B&I&UInternal Use Only. Not Authorized For Release.&U&I&B";
								sheet.PageSetup.HeaderMargin = 0.25;
							}
						}

						//					xlApp.Save("report.xls", SASaveMethod.saOpenInPlace, SAFileFormat.saFileFormatExcel2000);

                        
                        xlApp.Save("report.xlsx", Page.Response,SASaveMethod.saOpenInExcel, SAFileFormat.saFileFormatExcel2000);   

						//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp);
					}
					else 
					{
						NdbReportWord report = NdbReportFactory.GetNdbReportWord(reportName);
						report.DataBaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
						report.ReportName = reportName;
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

						Document doc = report.GenerateWordDocument();
						doc.Save("report.docx", SaveFormat.Docx, SaveType.OpenInWord, Page.Response);   
						//System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
					}
				} catch (Exception ex) {
					Page.Response.Write(ex.ToString());
				} finally {
					//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp);
					Response.End();
				}

			}
		}

        //the data for page format
        protected DataSet GetReportInfo(string reportID)
        {
            //StringBuilder sql = new StringBuilder(@" 
            //	SELECT programID,formID,ReportClassName from TReport where reportID='$reportID$'");	

            //sql.Replace("$reportID$", reportID); 							
            //DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            //return ds;
            //using (SqlConnection cn = new SqlConnection(ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString")))
            //{
            //    using (SqlCommand cmd = new SqlCommand())
            //    {
            //        cmd.Connection = cn;
            //        cmd.CommandText = "SELECT programID,formID,ReportClassName from TReport where reportID = '" + reportID + "'";
            //        cn.Open();

            //        SqlDataAdapter da = new SqlDataAdapter(cmd);
            //        DataSet ds = new DataSet();
            //        da.Fill(ds);
            //        return ds;
            //    }
            //}
            string sql = @"
				SELECT programID,formID,ReportClassName
				FROM TReport WHERE ReportId = @reportId ";
            SqlParameter[] parmReport = new SqlParameter[] { new SqlParameter("@reportId", SqlDbType.VarChar, 50) };
            parmReport[0].Value = reportID;
            return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parmReport);
        }
		
         
		#region Web Form Designer generated code
		override protected void OnInit(EventArgs e) {
			//
			// CODEGEN: This call is required by the ASP.NET Web Form Designer.
			//
			InitializeComponent();
			base.OnInit(e);
		}
		
		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent() {    
		}
		#endregion
	}
}
