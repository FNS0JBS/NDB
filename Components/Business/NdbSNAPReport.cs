/*
 * SNAPReport
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAPReport.cs 2     6/05/13 3:59p Jshi $
 * SNAP Quarterly Report 
 */
using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Drawing.Drawing2D;



using System.Drawing.Imaging;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;
//using SoftArtisans.ExcelWriter;
using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;

using Aspose.Words;
using Aspose.Words.Reporting;
using Aspose.Words.Drawing;
using Aspose.Cells;
using System.IO;


namespace Ndb8.Business
{
	/// <summary>
	/// Summary description for NdbSNAPReport.
	/// </summary>
	public class NdbSNAPReport: NdbReportWord
	{	
		public HttpResponse response;

		public static DataSet SNAPReportDS;

		public static string SNAPReportTemplateFileName, SNAPReportTemplateOutputFileName, SNAPReportOutputFileNamePrefix;

		//ReportQtrString corresponding to SNAPReportTime
		//currentQtrString corresponding to SNAPLatestReportTime
		//prevQtrString corresponding to SNAPPrevReportTime
		public static string SNAPReportTime,SNAPLatestReportTime, SNAPPrevReportTime;
		public static string ReportQtrString, currentQtrString, prevQtrString;
	
		public static string previousFY, currentFY;
	
		public static string currentQtr,FiscalMonth,prevSecMonth, prevFstMonth,currentMonth,QuarterRanger,currentYearRange;
		public static int iCurQtr, iPrevQtr, iCYMonthEnd, iCYMonthStart, iPrevCYmonthEnd, iPrevCYMonthStart;		
		public static int iFY,iStartFY,iStartMonth;
		public static ArrayList elementTitleList;
		public static DataSet DSIndPoverty,DSSNAPParticipants,DSUnemployIndiv;
		public static DataSet DSSNAPPartiByState,DSSNAPParticipationTrend;


		public NdbSNAPReport()
		{
			//
			// get Aspose License
			//			
			Aspose.Words.License licenseWords = new Aspose.Words.License();
			Aspose.Cells.License licenseCells = new Aspose.Cells.License();

			string LicenseDir = HttpContext.Current.Request.MapPath(@"../Components/Common/Aspose.Total.lic");
			licenseWords.SetLicense(LicenseDir);			
			licenseCells.SetLicense(LicenseDir);
		}

		public override Document GenerateWordDocument() 
		{
			SNAPReport SNAPRpt = new SNAPReport();
			
			//get the value from TimeTree to the variable currentFY 
			//in Quarterly SNAP Report it will be based on Quarterly			
			currentQtr=this.TimeIn.Split(new Char[]{','})[0];
			iFY=Convert.ToInt32(currentQtr.Substring(0,4));
			iStartFY=iFY-20;
			iStartMonth=(iStartFY-1)*100+10;

			//get Current Qtr, previous Qtr, Report Qtr, Previous Second Month, Previous First Month, Current Month,
			//Quarter Ranger, Previouse FY, Current FY
			switch (currentQtr.Substring(4,2))
			{
				case "Q1": 
					currentQtrString="December "+(Convert.ToInt32(currentQtr.Substring(0,4))-1).ToString();
					prevQtrString="September "+(Convert.ToInt32(currentQtr.Substring(0,4))-1).ToString();
					ReportQtrString="March "+currentQtr.Substring(0,4).ToString();					
					prevSecMonth="Oct " +(Convert.ToInt32(currentQtr.Substring(0,4))-1).ToString();
					prevFstMonth="Nov " +(Convert.ToInt32(currentQtr.Substring(0,4))-1).ToString();
					currentMonth="Dec " +(Convert.ToInt32(currentQtr.Substring(0,4))-1).ToString();
                    QuarterRanger="Sep v " + "Dec"; 
					currentYearRange=" (Oct-Dec)";
					previousFY=Convert.ToString((Convert.ToInt32(currentQtr.Substring(0,4))-1)).Substring(2,2);
					currentFY=currentQtr.Substring(2,2);					
					FiscalMonth="3";
					iCurQtr=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+12;
					iPrevQtr=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+9;
                    iCYMonthEnd=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+12;
					iCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+10;
                    iPrevCYmonthEnd=(Convert.ToInt32(currentQtr.Substring(0,4))-2)*100+12;
					iPrevCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-2)*100+10;
					break;

				case "Q2":
					currentQtrString="March "+currentQtr.Substring(0,4).ToString();
					prevQtrString="December "+ (Convert.ToInt32(currentQtr.Substring(0,4))-1).ToString();
					ReportQtrString="June " +currentQtr.Substring(0,4).ToString();
					prevSecMonth="Jan " +currentQtr.Substring(0,4).ToString();
					prevFstMonth="Feb " + currentQtr.Substring(0,4).ToString();
					currentMonth="Mar " + currentQtr.Substring(0,4).ToString();
                    QuarterRanger="Dec v " + "Mar";
					currentYearRange=" (Jan-Mar)";
					previousFY=Convert.ToString((Convert.ToInt32(currentQtr.Substring(0,4))-1)).Substring(2,2);
					currentFY=currentQtr.Substring(2,2);
					FiscalMonth="6";
					iCurQtr=Convert.ToInt32(currentQtr.Substring(0,4))*100+3;
					iPrevQtr=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+12;
					iCYMonthEnd=Convert.ToInt32(currentQtr.Substring(0,4))*100+3;
					iCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+10;
					iPrevCYmonthEnd=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+3;
					iPrevCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-2)*100+10;
				    break;

				case "Q3":
                     currentQtrString="June "+ currentQtr.Substring(0,4).ToString();
                     prevQtrString="March "+ currentQtr.Substring(0,4).ToString();;
                     ReportQtrString="September "+ currentQtr.Substring(0,4).ToString();
					 prevSecMonth="Apr " + currentQtr.Substring(0,4).ToString();
					 prevFstMonth="May " + currentQtr.Substring(0,4).ToString();
					 currentMonth="Jun " + currentQtr.Substring(0,4).ToString();
                     QuarterRanger="Mar v "+ "Jun";
					 currentYearRange=" (Apr-Jun)";
					 previousFY=Convert.ToString((Convert.ToInt32(currentQtr.Substring(0,4))-1)).Substring(2,2);
					 currentFY=currentQtr.Substring(2,2);
					 FiscalMonth="9";
					 iCurQtr=Convert.ToInt32(currentQtr.Substring(0,4))*100+6;
					 iPrevQtr=Convert.ToInt32(currentQtr.Substring(0,4))*100+3;
					 iCYMonthEnd=Convert.ToInt32(currentQtr.Substring(0,4))*100+6;
					 iCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+10;
					 iPrevCYmonthEnd=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+6;
					 iPrevCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-2)*100+10;
					break;

				case "Q4":
					currentQtrString="September "+ currentQtr.Substring(0,4).ToString();
					prevQtrString="June "+ currentQtr.Substring(0,4).ToString();;
					ReportQtrString="December "+ currentQtr.Substring(0,4).ToString();
					prevSecMonth="Jul " + currentQtr.Substring(0,4).ToString();
					prevFstMonth="Aug " + currentQtr.Substring(0,4).ToString();
					currentMonth="Sep " +currentQtr.Substring(0,4).ToString();
					QuarterRanger="Jun v "+"Sep";
					currentYearRange=" (Jul-Sep)";
					previousFY=Convert.ToString((Convert.ToInt32(currentQtr.Substring(0,4))-1)).Substring(2,2);
					currentFY=currentQtr.Substring(2,2);
					FiscalMonth="12";
					iCurQtr=Convert.ToInt32(currentQtr.Substring(0,4))*100+9;
					iPrevQtr=Convert.ToInt32(currentQtr.Substring(0,4))*100+6;
					iCYMonthEnd=Convert.ToInt32(currentQtr.Substring(0,4))*100+9;
					iCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+10;
					iPrevCYmonthEnd=(Convert.ToInt32(currentQtr.Substring(0,4))-1)*100+9;
					iPrevCYMonthStart=(Convert.ToInt32(currentQtr.Substring(0,4))-2)*100+10;
					break;
			}

			
			//get the value from LocationTree to the variable currentLocation
			//in Quarterly SNAP Report it will be only display for US 
				
		    getDTs();
			SNAPRpt.SetReport();
								
			SNAPReportDirector rd = new SNAPReportDirector();
			ISNAPReportBuilder rb;
			
			rb = new Builder_SNAP_Report();
			
			return rd.BuildReport(rb);					
		}

		protected override void GetTimeList() 
		{			
		}

		protected override void GetLocationList() 
		{			
		}
		//Get Datasets for SNAP Particaption, UnEmployed Individuals, Individuals in Poverty,
		//SNAP Participation by States
		public void getDTs()
		{
          StringBuilder IndivapplicationSql = new StringBuilder();
		  StringBuilder SNAPapplicationSql=new StringBuilder();
          StringBuilder UnempapplicationSql=new StringBuilder();
		  IndivapplicationSql.Append(GetIndividualsPovertySql());
		  IndivapplicationSql.Replace("$CurQtr$", NdbSNAPReport.iCurQtr.ToString());
          IndivapplicationSql.Replace("$StartMonth$",NdbSNAPReport.iStartMonth.ToString());
		  SNAPapplicationSql.Append(GetSNAPParticipantsSql());
          SNAPapplicationSql.Replace("$CurQtr$", NdbSNAPReport.iCurQtr.ToString());
		  SNAPapplicationSql.Replace("$StartMonth$",NdbSNAPReport.iStartMonth.ToString());
          UnempapplicationSql.Append(GetUnemployedIndividualsSql());
          UnempapplicationSql.Replace("$CurQtr$", NdbSNAPReport.iCurQtr.ToString());
          UnempapplicationSql.Replace("$StartMonth$",NdbSNAPReport.iStartMonth.ToString());
          DSIndPoverty= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,IndivapplicationSql.ToString() );
		  DSSNAPParticipants=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, SNAPapplicationSql.ToString());
          DSUnemployIndiv=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, UnempapplicationSql.ToString());  
		  DSSNAPPartiByState=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSNAPParSql());  
		  //DSSNAPParticipationTrend=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSNAPParticipationTrend());  
		}

		/*
		  get Individuals in Poverty (53001) until current FY group by FY
		 */
		private string GetIndividualsPovertySql()
		{
			return @"select FiscalYear, Round(Sum(CellValue)/1000000,1)as cellValue
                     from p1..TPermanentData 
                     where elementID in (53001)  and (CYMonth<=$CurQtr$ and CYMonth>=$StartMonth$)
                     group by elementID,FiscalYear
                     order by Fiscalyear";
		}
		/*
		 *  get SNAP Participants (30706) until current FY group by FY
		 * */
		private string GetSNAPParticipantsSql()
		{
			return @"select FiscalYear, Round(AVG(M.CellValue)/1000000,1) as cellValue
                     from 
                     (select sum(cellValue) as cellValue, elementID,CYMonth,FiscalYear
                      from s3..TMeasure030 
                      where elementID in (30706)  and (CYMonth<=$CurQtr$ and CYMonth>=$StartMonth$)
                      group by elementID,CYMonth, FiscalYear
                     ) M
                     group by FiscalYear
                    order by Fiscalyear";
		}
 
		/*
		 *  get Unemployed Individuals (52027) until current FY group by FY
		 * */
		private string GetUnemployedIndividualsSql()
		{
			return @"select FiscalYear,Round(AVG(M.CellValue)/1000000,1)
                     from 
                     (select sum(cellValue) as cellValue, elementID,CYMonth,FiscalYear
                      from p1..TPermanentData 
                      where elementID in (52027)  and (CYMonth<=$CurQtr$ and CYMonth>=$StartMonth$)
                      group by elementID,CYMonth, FiscalYear
                     ) M
                     group by FiscalYear
                    order by Fiscalyear";
		}
       
		//Get SNAP Participation by State Information using Stored Procedure POutputSNAPReport
		private string GetSNAPParSql()
		{
			string sql = "EXEC POutputSNAPReport " +				
				"@CurrentQuarter=" +iCurQtr.ToString()+ ", " +
				"@PrevQuarter=" + iPrevQtr.ToString();
			return sql;

		}
	    //Get SNAP Participation Trend by using Stored Procedure POutputSNAPParticipationTrend
		private string GetSNAPParticipationTrend()
		{
			string sql = "EXEC POutputSNAPParticipationTrend " +				
				"@CurrentQuarter=" +iCurQtr.ToString();
			return sql;
		}

	}

	struct SNAPReport 
	{   
		
		public string outputFileName, templateFile;		
		public string  reportName; 
				
		public void SetReport()
		{
			//set Report Name="SNAPReport"
			//set Input file Name to SNAPReportTemplateFileName
			reportName = "SNAPReport";			
			NdbSNAPReport.SNAPReportTemplateFileName = HttpContext.Current.Request.MapPath(".") + "/template/QtrSNAPReport.docx";									
		}		
		
		public static string ProperCase(string stringInput)  
		{  
			System.Text.StringBuilder sb = new System.Text.StringBuilder();  
			bool fEmptyBefore = true;  
			foreach (char ch in stringInput)  
			{  
				char chThis = ch;  
				if (Char.IsWhiteSpace(chThis))  
					fEmptyBefore = true;  
				else  
				{  
					if (Char.IsLetter(chThis) && fEmptyBefore)  
						chThis = Char.ToUpper(chThis);  
					else 
						chThis = Char.ToLower(chThis);  
					fEmptyBefore = false;  
				}  
				sb.Append(chThis);  
			}  
			return sb.ToString();  
		} 
 			
	}

	// Quarterly SNAP Report Builder
	class SNAPReportDirector
	{		
		// Builder uses a complex series of steps
		public Document BuildReport(ISNAPReportBuilder builder)
		{
			//
			builder.OpenFile();
			builder.GetDataSet();
			builder.MergeWord();
			builder.MergeChart();
			return builder.SaveFile();
		}		
	}

	interface ISNAPReportBuilder
	{		
		void OpenFile();
		void GetDataSet();
		void MergeWord();
		void MergeChart();
		Document SaveFile();		
	}


	//Inherits from Interface ISNAPReportBuilder
	//Interface ISNAPReportBuilder has function: 
	//OpenFile(),GetDataSet(),MergeWord(),MergeChart(),SaveFile()
	// Builder_SNAP_Report will implement these five functions

	class Builder_SNAP_Report: ISNAPReportBuilder
	{					
		Document doc; 
		//store the fieldName and fieldValues 
		string [] fieldNames = new string[] {""};			
		object[] fieldValues = new object[1];

		public void OpenFile()
		{
			SNAPFileDirector fd = new SNAPFileDirector();
			ISNAPFileBuilder fb;
			fb = new Builder_SNAP_File(); 
			fd.OpenSaveReport(fb);
			doc = new Document(NdbSNAPReport.SNAPReportTemplateFileName);
		}
		public void GetDataSet()
		{
			DataSetSNAPDirector dd = new DataSetSNAPDirector();
			ISNAPDataSetBuilder db;
			db = new Builder_SNAP_DataSet();
			NdbSNAPReport.SNAPReportDS = dd.GenerateDataSet(db);
		}
		public void MergeWord()
		{
			doc.MailMerge.MergeField += new MergeFieldEventHandler(GetFactReportWordInfo);
			
		}
		public void MergeChart()
		{
			doc.MailMerge.MergeImageField += new MergeImageFieldEventHandler(GetFactReportChartInfo);			
		}
		public Document SaveFile()
		{
			doc.MailMerge.Execute(fieldNames, fieldValues);		
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[0];
			dt.TableName="SNAPReports";
			doc.MailMerge.ExecuteWithRegions(dt);

			return doc;
			//doc.Save(EFRpt.outputFileName, SaveFormat.Doc, SaveType.OpenInWord, EFReportConfiguSNAPRation.response);
		}

		private void GetFactReportWordInfo(object sender, MergeFieldEventArgs e)
		{
			WordSNAPDirector wd = new WordSNAPDirector();
			if(!(e.FieldName.ToUpper().Equals("SNAPREPORTS")||e.FieldName.ToUpper().Equals("STATENAME")||e.FieldName.ToUpper().Equals("PREVSECVALUE")||e.FieldName.ToUpper().Equals("CHANGEPERCENT")||e.FieldName.ToUpper().Equals("PREVFSTVALUE")||
				e.FieldName.ToUpper().Equals("CURRENTVALUE")||e.FieldName.ToUpper().Equals("RANK")))

			{
				iSNAPWordSNAPBuilder wb = new Builder_SNAP_Word(e.FieldName.ToString());
				e.Text = wd.GenerateWord(wb);		
			}
		}
		private void GetFactReportChartInfo(object sender, MergeImageFieldEventArgs e)
		{
			ChartSNAPDirector cd = new ChartSNAPDirector();			
			ISNAPChartBuilder cb = new Builder_SNAP_Chart(e.FieldName.ToString());
			e.ImageStream = cd.GenerateChart(cb);
		}		
	}

	// Build File

	class SNAPFileDirector
	{
		public SNAPReport OpenSaveReport(ISNAPFileBuilder builder)
		{
			return builder.FileIt();
		}		
	}

	interface ISNAPFileBuilder
	{		
		SNAPReport FileIt();		
	}

	class Builder_SNAP_File: ISNAPFileBuilder
	{
		SNAPReport EFRpt = new SNAPReport();
		
		public SNAPReport FileIt()
		{
			iSNAPReportFactory HRFactory = new SNAPReport_Fact();
			iSNAPProduct_Template EFReport_Template = HRFactory.GetReportTemplate();
			iSNAPProduct_OutputFile EFReport_OutputFile = HRFactory.GetOutputFile();			
			EFRpt.outputFileName = EFReport_OutputFile.DoIt();
			EFRpt.templateFile = EFReport_Template.DoIt();						
			return EFRpt;
		}
		
	}	
	
	// Build Chart
	class ChartSNAPDirector
	{
		public MemoryStream GenerateChart(ISNAPChartBuilder builder)
		{
			return builder.ChartIt();
		}		
	}

	interface ISNAPChartBuilder
	{		
		MemoryStream ChartIt();		
	}

	class Builder_SNAP_Chart: ISNAPChartBuilder
	{
		protected string fn;
		public Builder_SNAP_Chart(string fieldName)
		{
			this.fn = fieldName;
		}
		public MemoryStream ChartIt()
		{
			iSNAPReportFactory HRFactory = new SNAPReport_Fact();
			iSNAPProduct_Chart EFReport_Chart = HRFactory.GetReportChart();
			MemoryStream ms = EFReport_Chart.DoIt(fn);			
			return ms;
		}		
	}	
	
	// Build Word
	class WordSNAPDirector
	{
		public string GenerateWord(iSNAPWordSNAPBuilder builder)
		{
			return builder.WordIt();
		}		
	}

	interface iSNAPWordSNAPBuilder
	{		
		string WordIt();		
	}

	class Builder_SNAP_Word: iSNAPWordSNAPBuilder
	{
		protected string fn;

		public Builder_SNAP_Word(string fieldName)
		{
			this.fn = fieldName;
		}
		public SNAPReport FileIt()
		{
			return new SNAPReport();
		}
		public MemoryStream ChartIt()
		{
			return new MemoryStream();
		}
		public string WordIt()
		{
			iSNAPReportFactory HRFactory = new SNAPReport_Fact();
			iSNAPProduct_Word EFReport_Word = HRFactory.GetReportWord();
			return EFReport_Word.DoIt(fn);		
		}
		public DataSet GetEFReportDataSet()
		{
			return new DataSet();
		}
	}	
	
	// Build DataSet
	class DataSetSNAPDirector
	{
		public DataSet GenerateDataSet(ISNAPDataSetBuilder builder)
		{
			return builder.GetEFReportDataSet();
		}
	}

	interface ISNAPDataSetBuilder
	{		
		DataSet GetEFReportDataSet();
	}
	class Builder_SNAP_DataSet: ISNAPDataSetBuilder
	{
		public DataSet GetEFReportDataSet()
		{
			iSNAPReportFactory HRFactory = new SNAPReport_Fact();
			iSNAPProduct_DataSet EFReport_DataSet = HRFactory.GetReportDataSet();			
			return EFReport_DataSet.DoIt("Quarterly");
		}
	}	

	

	// Qtr SNAP Report Factory
	interface iSNAPReportFactory
	{
		iSNAPProduct_DataSet GetReportDataSet();
		iSNAPProduct_Chart GetReportChart();
		iSNAPProduct_Word GetReportWord();
		iSNAPProduct_Template GetReportTemplate();
		iSNAPProduct_OutputFile GetOutputFile();
	}
	//Class SNAPReport_Fact inherits from Interface iSNAPReportFactory
	//iSNAPReportFactory has five functions: GetReportDataSet(),GetReportChart(),GetReportWord(),GetReportTemplate(),GetOutputFile()
	// SNAPReport_Fact should implement these five functions. 
	
	class SNAPReport_Fact :iSNAPReportFactory
	{

		public iSNAPProduct_DataSet GetReportDataSet()
		{
			return new SNAP_Report_DataSet(); 
		}
		
		public iSNAPProduct_Chart GetReportChart()
		{
			return new SNAP_Report_Chart(); 
		}
		public iSNAPProduct_Word GetReportWord()
		{
			return new SNAP_Report_Word(); 
		}
		public iSNAPProduct_Template GetReportTemplate()
		{
			return new SNAP_Report_Template(); 
		}
		public iSNAPProduct_OutputFile GetOutputFile()
		{
			return new SNAP_Report_OutputFile(); 
		}
	}	
	
	interface iSNAPProduct_DataSet
	{
		DataSet DoIt(string fieldName);
	}

	interface iSNAPProduct_Chart
	{
		MemoryStream DoIt(string fieldName);
	}

	interface iSNAPProduct_Word
	{
		string DoIt(string fieldName);
	}

	interface iSNAPProduct_Template
	{
		string DoIt();
	}

	interface iSNAPProduct_OutputFile
	{
		string DoIt();
	}
	
	//class SNAP_Report_DataSet inherits from iSNAPProduct_DataSet
	// iSNAPProduct_DataSet has the function DoIt(). 
	// class SNAP_Report_DataSet should implement it 

	class SNAP_Report_DataSet : iSNAPProduct_DataSet
	{
		public DataSet DoIt(string fieldName)
		{
		
			SNAPReportDataSetFactory HRDataSetFactory = new SNAPReportDataSetFactory();
			//Decides which object must create.
		
			iSNAPDataSet HRDS = HRDataSetFactory.GetDataSet(fieldName);
			
			return HRDS.GetReportDataSet();
		}
	}
	
	//class SNAP_Report_Chart inherits from iSNAPProduct_Chart
	// iSNAPProduct_Chart has the function DoIt(). 
	// class SNAP_Report_Chart should implement it 

	class SNAP_Report_Chart : iSNAPProduct_Chart
	{
		public MemoryStream DoIt(string fieldName)
		{		
			SNAPReportChartFactory HRChartFactory = new SNAPReportChartFactory();				
			iSNAPChart HRChart = HRChartFactory.GetChart(fieldName);			
			return HRChart.GetReportChart();
		}
	} 	

	//class SNAP_Report_Word inherits from iSNAPProduct_Word
	// iSNAPProduct_Word has the function DoIt(). 
	// class SNAP_Report_Word should implement it 
	class SNAP_Report_Word : iSNAPProduct_Word
	{
		public string DoIt(string fieldName)
		{			
			SNAPReportWordFactory HRWordFactory = new SNAPReportWordFactory();			
			iSNAPWord HRWord = HRWordFactory.GetWord(fieldName);			
			return HRWord.GetReportWord();
		}
	} 
	
	//class SNAP_Report_Template inherits from iSNAPProduct_Template
	// iSNAPProduct_Template has the function DoIt(). 
	// class SNAP_Report_Template should implement it 
	class SNAP_Report_Template : iSNAPProduct_Template
	{
		public string DoIt()
		{
			return NdbSNAPReport.SNAPReportTemplateFileName;
		}
	} 	

	class SNAP_Report_OutputFile : iSNAPProduct_OutputFile
	{
		public string DoIt()
		{
			return NdbSNAPReport.SNAPReportOutputFileNamePrefix + NdbSNAPReport.SNAPReportTemplateOutputFileName;
		}
	} 
	

	// Quarterly SNAP Report Word Factory
	class SNAPReportWordFactory
	{
		public iSNAPWord GetWord(string fieldName)
		{
			iSNAPWord HWord = null;
			
			string ClassName = "Ndb8.Business.HWord_" + fieldName;
			
			HWord = (iSNAPWord)System.Reflection.Assembly.Load("Ndb8").CreateInstance(ClassName);
			
			return HWord;
		}
	}
	interface iSNAPWord
	{
		string GetReportWord();
	}

	// Common fields classes

	//Get variable SNAPReportTime 
	class HWord_SNAPReportTime: iSNAPWord
	{
		public string GetReportWord()
		{
			return NdbSNAPReport.ReportQtrString;
		}
	}

	//Get Variable SNAPLatestReportTime
	class HWord_SNAPLatestReportTime : iSNAPWord
	{
		public string GetReportWord()
		{
			return NdbSNAPReport.currentQtrString;
		}
	}

	//Get Variable SNAPPrevReportTime
	class HWord_SNAPPrevReportTime : iSNAPWord
	{
		public string GetReportWord()
		{
			return NdbSNAPReport.prevQtrString;
		}
	}

	//Get Variable PrevSecond Month
	class HWord_PrevSecMonth : iSNAPWord
	{
		public string GetReportWord()
		{
			return NdbSNAPReport.prevSecMonth;
		}
	}
	//Get Vairiable Previous First Month
	class HWord_PrevFstMonth : iSNAPWord
	{
		public string GetReportWord()
		{
			return NdbSNAPReport.prevFstMonth;
		}
	}

	//Get Variable CurrentMOnth
	class HWord_CurrentMonth : iSNAPWord
	{
		public string GetReportWord()
		{
			return NdbSNAPReport.currentMonth;
		}
	}

	//Get Variable Quarter Ranger
	class HWord_QuarterRange : iSNAPWord
	{
		public string GetReportWord()
		{
			return NdbSNAPReport.QuarterRanger;
		}
	}
         

   // Get Variable Per person Count
	class HWord_PerpersonCount : iSNAPWord
	{
		public string GetReportWord()
		{
			HSNAPReportNDBProgram p = new PerpersonCount();
			return p.GetFigure();
		}
	}

	//Get Variable People Change Count
	class HWord_PeopleChangedCount : iSNAPWord
	{
		public string GetReportWord()
		{
			HSNAPReportNDBProgram p = new PeopleChangedCount();
			return p.GetFigure();
		}
	}

	//Get Variable People Change Percent
	class HWord_PeopleChangedPct : iSNAPWord
	{
		public string GetReportWord()
		{
			HSNAPReportNDBProgram p = new PeopleChangedPct();
			return p.GetFigure();
		}
	}
	
	//Get Variable Months
	class HWord_Months : iSNAPWord
	{
		public string GetReportWord()
		{
			DataTable dt=NdbSNAPReport.DSSNAPParticipationTrend.Tables[0];
			if(dt.Rows.Count>0)
			{
				if (Convert.ToInt32(dt.Rows[0][0].ToString())>0)
				{
					string strMonth=dt.Rows[0][0].ToString();
					if(strMonth.Length==1)
					{
						if(strMonth.Equals("1"))
						{
							strMonth=strMonth+"st";
						}
						else if(strMonth.Equals("2"))
						{
							strMonth=strMonth+"nd";
						}
						else if(strMonth.Equals("3"))
						{
							strMonth=strMonth+"rd";
						}
						else 
						{
							strMonth=strMonth+"th";
						}
					}
					else 
					{
						if(strMonth.Substring(strMonth.Length-1,1).Equals("1"))
						{
							if(strMonth.Substring(strMonth.Length-2,1).Equals("1"))
							{
								strMonth=strMonth+"th";
							}
							else 
							{
								strMonth=strMonth+"st";
							}
						}
						else if(strMonth.Substring(strMonth.Length-1,1).Equals("2"))
						{
							strMonth=strMonth+"nd";
						}
						else if(strMonth.Substring(strMonth.Length-1,1).Equals("3"))
						{
							strMonth=strMonth+"rd";
						}
						else
						{
                           strMonth=strMonth+"th";
						}


					}
				   return NdbSNAPReport.currentQtrString+ " is the " + strMonth+ " consecutive month of record high participation.";
				
				}
				else 
				{
					return "";
				}

			}
			else 
			{
				return "";
			}
		}
	}

	//Get Variable IncreaseStateCount
	class HWord_IncreaseStateCount : iSNAPWord
	{
		public string GetReportWord()
		{
          
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[2];
			if(dt.Rows.Count>0)
			{
				return dt.Rows[0][0].ToString();
			}
			else 
			{
				return "0";
			}
		}
	}
	//Get Variable DecreaseStateCount
	class HWord_DecreaseStateCount : iSNAPWord
	{
		public string GetReportWord()
		{
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[2];
			if(dt.Rows.Count>0)
			{
				return dt.Rows[0][1].ToString();
			}
			else 
			{
				return "0";
			}


		}
	}
	//Get Variable Above 5 Percentage
	class HWord_Above5pctCount: iSNAPWord
	{
		public string GetReportWord()
		{
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[2];
			if(dt.Rows.Count>0)
			{
				return dt.Rows[0][2].ToString();
			}
			else 
			{
				return "0";
			}
		}
	}
	//Get Variable States Above 5 Percentage
	class HWord_States: iSNAPWord
	{
		public string GetReportWord()
		{
			string strState="";
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[3];
			if (dt.Rows.Count>0)
			{
				strState="(";
				for (int i=0;i<dt.Rows.Count;i++)
				{
					strState=strState+dt.Rows[i][0].ToString();
					if (i<dt.Rows.Count-1)
                        strState=strState+" , ";
				}
				strState=strState+ ")";
			}
			return strState;
		}
	}
    //Get Variable US Previous Second Month Value 
	class HWord_USPrevSecValue: iSNAPWord
	{
		public string GetReportWord()
		{
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[1];
			if(dt.Rows.Count>0) 
			{
               return dt.Rows[0][0].ToString();
			}
			else 
			{
				return "";
			}
		}
	}

	//Get Variable US Previous First Month Value 
	class HWord_USPrevFstValue: iSNAPWord
	{
		public string GetReportWord()
		{
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[1];
			if(dt.Rows.Count>0) 
			{
				return dt.Rows[0][1].ToString();
			}
			else 
			{
				return "";
			}
			
		}
	}
 
	//Get Variable US Current Month  Value 
	class HWord_USCurrentValue: iSNAPWord
	{
		public string GetReportWord()
		{
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[1];
			if(dt.Rows.Count>0) 
			{
				return dt.Rows[0][2].ToString();
			}
			else 
			{
				return "";
			}
			
		}
	}

	//Get Variable US Change Percent in Current Quarter compared with previous Quarter 
	class HWord_USChangePercent: iSNAPWord
	{
		public string GetReportWord()
		{
			DataTable dt=NdbSNAPReport.DSSNAPPartiByState.Tables[1];
			if(dt.Rows.Count>0) 
			{
				return dt.Rows[0][3].ToString();
			}
			else 
			{
				return "";
			}
			
		}
	}


	// TABLES
	//Table 1 Row 1 Column 2
	class HWord_SNAPT1R1B1 : iSNAPWord
	{
		public string GetReportWord()
		{
			HSNAPReportNDBProgram p = new SNAPT1R1B1();
			return p.GetFigure();
		}
	}

	//Table 1 Row 1 Column 3
	class HWord_SNAPT1R1C1 : iSNAPWord
	{
		public string GetReportWord()
		{
			HSNAPReportNDBProgram p = new SNAPT1R1C1();
			return p.GetFigure();
		}
	}

	//Table 1 Row 1 Column 4
	class HWord_SNAPT1R1D1 : iSNAPWord
	{
		public string GetReportWord()
		{
			HSNAPReportNDBProgram p = new SNAPT1R1D1();
			return p.GetFigure();
		}
	}

	//Table 1 Row 1 Column 5
	class HWord_SNAPT1R1E1 : iSNAPWord
	{
		public string GetReportWord()
		{
			HSNAPReportNDBProgram p = new SNAPT1R1E1();
			return p.GetFigure();
		}
	}

   //Table 1 Row 2 Column 1
	class HWord_SNAPT1R2A1 : iSNAPWord
	{
		public string GetReportWord()
		{
			return "Fiscal Year " + NdbSNAPReport.currentFY+NdbSNAPReport.currentYearRange; 
		}
	}

	//Table 1 Row 2 Column 2
	class HWord_SNAPT1R2B1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R2B1();
			return p.GetFigure();
		}
	}

	//Table 1 Row 2 Column 3
	class HWord_SNAPT1R2C1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R2C1();
			return p.GetFigure();
		}
	}

	//Table 1 Row 2 Column 4
	class HWord_SNAPT1R2D1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R2D1();
			return p.GetFigure();
		}
	}

	//Table 1 Row 2 Column 5
	class HWord_SNAPT1R2E1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R2E1();
			return p.GetFigure();
		}
	}


	//Table 1 Row 3 Column 1
	class HWord_SNAPT1R3A1 : iSNAPWord
	{
		public string GetReportWord()
		{
			return "Fiscal Year " + NdbSNAPReport.previousFY+ NdbSNAPReport.currentYearRange; 
		}
	}

	//Table 1 Row 3 Column 2
	class HWord_SNAPT1R3B1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R3B1();
			return p.GetFigure();
		}
	}

	//Table 1 Row 3 Column 3
	class HWord_SNAPT1R3C1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R3C1();
			return p.GetFigure();
		}
	}

	class HWord_SNAPT1R3D1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R3D1();
			return p.GetFigure();
		}
	}

	class HWord_SNAPT1R3E1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R3E1();
			return p.GetFigure();
		}
	}

	
	class HWord_SNAPT1R4B1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R4B1();
			return p.GetFigure();
		}
	}

	class HWord_SNAPT1R4C1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R4C1();
			return p.GetFigure();
		}
	}

	class HWord_SNAPT1R4D1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R4D1();
			return p.GetFigure();
		}
	}

	class HWord_SNAPT1R4E1 : iSNAPWord
	{
		public string GetReportWord()
		{			
			HSNAPReportNDBProgram p = new SNAPT1R4E1();
			return p.GetFigure();
		}
	}	
	

	// Quarterly SNAP Report Chart Factory
	class SNAPReportChartFactory
	{
		public iSNAPChart GetChart(string fieldName)
		{
			
			iSNAPChart HChart = null;

			string ClassName = "Ndb8.Business.HChart_" + fieldName;

			HChart = (iSNAPChart)System.Reflection.Assembly.Load("Ndb8").CreateInstance(ClassName);
			
			return HChart;
		}
	}
	interface iSNAPChart
	{
		MemoryStream GetReportChart();
	}
	
	class HChart_A1 : iSNAPChart
	{
		public MemoryStream GetReportChart()
		{
			HSNAPReportNDBProgram p = new A1();
			
			return p.GetChart();
		}
	}

	
	// Quarterly SNAP Report DataSet Factory
		
	class SNAPReportDataSetFactory
	{
		public iSNAPDataSet GetDataSet(string fieldName)
		{
			iSNAPDataSet HDataSet = null;
			
			string ClassName = "Ndb8.Business.HDataSet_" + fieldName;

			HDataSet = (iSNAPDataSet)System.Reflection.Assembly.Load("Ndb8").CreateInstance(ClassName);
			
			return HDataSet;
		}
	}

	interface iSNAPDataSet
	{
		DataSet GetReportDataSet();
	}

	class HDataSet_Quarterly : iSNAPDataSet
	{			
		public DataSet GetReportDataSet()
		{			
			return GetDataSet();
		}

		private DataSet GetDataSet()
		{
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetSQL());
		}		

		private string GetSQL()
		{				
			StringBuilder applicationSql = new StringBuilder();
			applicationSql.Append(GetPeopleHouseholdBenefitSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetTotalProgramCostSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetPeopleHouseholdBenefitCurYTDSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetPeopleHouseholdBenefitPrevYTDSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetTotalProgramCostCurYTDSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetTotalProgramCostPrevYTDSql());
			applicationSql.Append(" union ");
			applicationSql.Append(PeopleHouseholdBenefitChangeYTDSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetTotalProgramCostChangeYTDSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetAvgBenefitPerPersonSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetIncreasedPepeopleSql());
			applicationSql.Append(" union ");
			applicationSql.Append(GetIncreasePeoplePctSql());			

			applicationSql.Replace("$CurQtr$", NdbSNAPReport.iCurQtr.ToString());
			applicationSql.Replace ("$PrevQtr$",NdbSNAPReport.iPrevQtr.ToString());
			applicationSql.Replace("$CYMonthEnd$", NdbSNAPReport.iCYMonthEnd.ToString());
            applicationSql.Replace("$CYMonthStart$", NdbSNAPReport.iCYMonthStart.ToString());
			applicationSql.Replace("$PrevCYMonthEnd$", NdbSNAPReport.iPrevCYmonthEnd.ToString());
			applicationSql.Replace("$PrevCYMonthStart$", NdbSNAPReport.iPrevCYMonthStart.ToString());
			return applicationSql.ToString();
		}

		// Query 

		/*
          get SNAP Participants (30706), households (30708), Benefits (30003) of current Month
        */
		private string GetPeopleHouseholdBenefitSql()
		{

			return @" select CASE
                             WHEN elementID=30706 THEN Round(sum(cellValue)/1000000,1) 
                             WHEN elementID =30708 THEN Round(sum(cellValue)/1000000,1) 
                             WHEN elementID =30003 THEN Round(sum(cellValue)/1000000000,1)
                             END  as cellValue, elementID
                      from s3..TMeasure030 
                      where elementID in (30706, 30708, 30003)  and CYMonth=$CurQtr$
                       group by elementID";
		}

		/*
          get Total Program Cost (60002) of current Month
         */
		private string GetTotalProgramCostSql()
		{
			return @"select Round(sum(cellValue)/1000000000,1) as cellValue, elementID
                     from s3..TMeasure060 
                     where elementID=60002  and CYMonth=$CurQtr$  
                     group by elementID";
		}

		/*
          get SNAP Participants (30706000000), households (30708000000), Benefits (30003000000) of YTD for Current Year
        */
		private string GetPeopleHouseholdBenefitCurYTDSql()
		{
			return @"select
                     CASE WHEN elementID=30706 THEN Round(AVG(M.CellValue)/1000000,1)
                          WHEN elementID=30708 THEN Round(AVG(M.CellValue)/1000000,1)
                          ELSE Round(SUM(M.CellValue)/1000000000,1) END CellValue,
                     CASE WHEN elementID=30706  THEN 30706000000
                          WHEN elementID=30708  THEN 30708000000
                          WHEN elementID=30003  THEN 30003000000
                          ELSE elementID   
                          END elementID
                     from 
                     (select sum(cellValue) as cellValue, elementID,CYMonth
                      from s3..TMeasure030 
                      where elementID in (30706, 30708, 30003)  and (CYMonth<=$CYMonthEnd$ and CYMonth>=$CYMonthStart$)
                       group by elementID,CYMonth
                      ) M
                      group by elementID";
		}

		/*
          get SNAP Participants (30706999999), households (30708999999), Benefits (30003999999) of YTD for Previous Year
        */
		private string GetPeopleHouseholdBenefitPrevYTDSql()
		{
			return @"select
                    CASE WHEN elementID=30706 THEN Round(AVG(M.CellValue)/1000000,1)
                         WHEN elementID=30708 THEN Round(AVG(M.CellValue)/1000000,1)
                         ELSE Round(SUM(M.CellValue)/1000000000,1) END CellValue, 
                    CASE WHEN elementID=30706  THEN 30706999999
                         WHEN elementID=30708  THEN 30708999999
                         WHEN elementID=30003  THEN 30003999999
                         ELSE elementID   
                    END elementID
                   from 
                   (select sum(cellValue) as cellValue, elementID,CYMonth
                    from s3..TMeasure030 
                    where elementID in (30706, 30708, 30003)  and (CYMonth<=$PrevCYMonthEnd$ and CYMonth>=$PrevCYMonthStart$)
                    group by elementID,CYMonth
                   ) M
                  group by elementID";
		}
        
		/*
         get Total Program Cost (60002000000) of YTD for current year
        */
		private string GetTotalProgramCostCurYTDSql()
		{
			return @"select Round(SUM(M.CellValue)/1000000000,1) as CellValue, 60002000000
                     from 
                     (select sum(cellValue) as cellValue, elementID,CYMonth
                      from s3..TMeasure060 
                      where elementID=60002 and (CYMonth<=$CYMonthEnd$ and CYMonth>=$CYMonthStart$)
                       group by elementID,CYMonth
                      ) M
                      group by elementID";
		}

		/*
           get Total Program Cost (60002999999) of YTD for previous year
        */

		private string GetTotalProgramCostPrevYTDSql()
		{
			return @"select Round(SUM(M.CellValue)/1000000000,1) as CellValue, 60002999999
                    from 
                    (select sum(cellValue) as cellValue, elementID,CYMonth
                     from s3..TMeasure060 
                     where elementID=60002  and (CYMonth<=$PrevCYMonthEnd$ and CYMonth>=$PrevCYMonthStart$)
                     group by elementID,CYMonth
                    ) M
                    group by elementID";
		}

		/*
           get SNAP Participants (30706888888), households (30708888888), Benefits (30003888888) of Change YTD from Prior Year
        */
		private string PeopleHouseholdBenefitChangeYTDSql()
		{
			return @"select
                     CASE 
                         WHEN prevM.cellValue is null or prevM.cellValue=0 THEN 0
                         ELSE Round((curM.cellValue-prevM.cellValue)/prevM.cellValue *100,1) 
                     END  cellValue, 
                     CASE WHEN curM.elementID=30706 THEN 30706888888
                     WHEN curM.elementID=30708 THEN 30708888888
                     WHEN curM.elementID=30003 THEN 30003888888
                     ELSE curM.elementID   
                     END elementID
                     from 
                      (select
                       CASE WHEN elementID=30706 THEN AVG(M.CellValue)
                            WHEN elementID=30708 THEN AVG(M.CellValue)
                            ELSE SUM(M.CellValue) END CellValue, elementID
                       from 
                        (select sum(cellValue) as cellValue, elementID,CYMonth
                         from s3..TMeasure030 
                         where elementID in (30706, 30708, 30003)  and (CYMonth<=$CYMonthEnd$ and CYMonth>=$CYMonthStart$)
                         group by elementID,CYMonth
                        ) M
                      group by elementID) as CurM
                   left Join 
                  (select
                   CASE WHEN elementID=30706 THEN AVG(M.CellValue)
                        WHEN elementID=30708 THEN AVG(M.CellValue)
                        ELSE SUM(M.CellValue) END CellValue, 
                  elementID
                  from 
                      (select sum(cellValue) as cellValue, elementID,CYMonth
                       from s3..TMeasure030 
                       where elementID in (30706, 30708, 30003)  and (CYMonth<=$PrevCYMonthEnd$ and CYMonth>=$PrevCYMonthStart$)
                       group by elementID,CYMonth
                       ) M
                 group by elementID
                ) as prevM 
                on curM.elementID=prevM.elementID";
		}
   
		/*
           get Total Program Cost (60002888888) of current Month
        */
		private string GetTotalProgramCostChangeYTDSql()
		{
			return @"select
                     CASE WHEN prevProgram.cellValue is null or prevProgram.cellValue=0 THEN 0
                     ELSE Round((curProgram.cellValue-prevProgram.cellValue)/prevProgram.cellValue *100,1) 
                      END  cellValue, 
                      60002888888 as elementID
                     from 
                     (select SUM(M.CellValue) as CellValue, elementID
                      from 
                      (select sum(cellValue) as cellValue, elementID,CYMonth
                       from s3..TMeasure060 
                       where elementID=60002 and (CYMonth<=$CYMonthEnd$ and CYMonth>=$CYMonthStart$)
                        group by elementID,CYMonth
                       ) M
                       group by elementID 
                      ) curProgram
                     left Join 
                    (
                       select SUM(M.CellValue) as CellValue, elementID
                       from 
                       (select sum(cellValue) as cellValue, elementID,CYMonth
                        from s3..TMeasure060 
                        where elementID=60002  and (CYMonth<=$PrevCYMonthEnd$ and CYMonth>=$PrevCYMonthStart$)
                        group by elementID,CYMonth
                      ) M
                       group by elementID
                     ) prevProgram
                     on curProgram.elementID=prevProgram.elementID";
		 }

		/*
          get Avegerge benefit of Per person (3000330706) for current Month
        */
		private string GetAvgBenefitPerPersonSql()
		{
			return @"select 
                     CASE WHEN T30706.cellValue is null or T30706.cellValue=0 THEN 0 
                          ELSE Round(T30003.cellvalue/T30706.cellValue,2) END cellvalue , 
                     3000330706 as elementID 
                     from 
                     (select sum(cellValue) as cellValue, elementID
                      from s3..TMeasure030 
                      where elementID=30003  and CYMonth=$CurQtr$
                      group by elementID
                      ) T30003,
                     (select sum(cellValue) as cellValue, elementID
                      from s3..TMeasure030 
                      where elementID=30706  and CYMonth=$CurQtr$
                      group by elementID
                     ) T30706";
		}

		/*
           Get Increased # People (30706777777) from previous Qtr
        */
		private string GetIncreasedPepeopleSql()
		{
			return @"select 
                     CASE WHEN TP30706.cellValue is null or TP30706.cellValue=0 THEN Round(T30706.cellValue/1000000,1) 
                           ELSE Round((T30706.cellvalue - TP30706.cellValue)/1000000,1) END cellvalue , 
                      30706777777 as elementID 
                      from 
                       (select sum(cellValue) as cellValue, elementID
                        from s3..TMeasure030 
                        where elementID=30706  and CYMonth=$CurQtr$
                        group by elementID
                        ) T30706,
                      (select sum(cellValue) as cellValue, elementID
                       from s3..TMeasure030 
                       where elementID=30706  and CYMonth=$PrevQtr$
                       group by elementID
                       ) TP30706";
		}

		/*
         Get Increased % People (30706666666) from previous Qtr
        */
		private string GetIncreasePeoplePctSql()
		{
			return @"select 
                     CASE WHEN TPP30706.cellValue is null or TPP30706.cellValue=0 THEN 0 
                     ELSE Round((T30706.cellvalue - TPP30706.cellValue)/TPP30706.cellValue*100,1) END cellvalue , 
                     30706666666 as elementID 
                    from 
                    (select sum(cellValue) as cellValue, elementID
                     from s3..TMeasure030 
                     where elementID=30706  and CYMonth=$CurQtr$
                     group by elementID
                    ) T30706,
                   (select sum(cellValue) as cellValue, elementID
                    from s3..TMeasure030 
                    where elementID=30706  and CYMonth=$PrevQtr$
                     group by elementID
                    ) TPP30706";
		}	
	}
	
	

	// NDB Programs
	
	// Common fields

	class PerpersonCount: HSNAPReportNDBProgram
	{
		// Constructor 
		public PerpersonCount() 
		{  
			base.ElementID = "3000330706";
			base.Currency =true;
			base.FigureUnit = "D2";
		}
	}

	class PeopleChangedCount : HSNAPReportNDBProgram
	{
		// Constructor 
		public PeopleChangedCount() 
		{  
			base.ElementID = "30706777777";
			base.Currency =false;
			base.FigureUnit = "M";
		}
	}
   
	class PeopleChangedPct : HSNAPReportNDBProgram
	{
		// Constructor 
		public PeopleChangedPct() 
		{  
			base.ElementID = "30706666666";
			base.Currency =false;
			base.FigureUnit = "Percent";
		}
	}
	
	class IncreaseStateCount : HSNAPReportNDBProgram
	{
		// Constructor 
		public IncreaseStateCount() 
		{  
			base.ElementID = "";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}
      
	class DecreaseStateCount : HSNAPReportNDBProgram
	{
		// Constructor 
		public DecreaseStateCount() 
		{  
			base.ElementID = "";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class Above5pctCount : HSNAPReportNDBProgram
	{
		// Constructor 
		public Above5pctCount() 
		{  
			base.ElementID = "";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}
   
	class States : HSNAPReportNDBProgram
	{
		// Constructor 
		public States() 
		{  
			base.ElementID = "";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	// table 1
	class SNAPT1R1B1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R1B1() 
		{  
			base.ElementID = "30706";
			base.Currency =false;
			base.FigureUnit = "M";
		}
	}

	class SNAPT1R1C1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R1C1() 
		{  
			base.ElementID = "30708";
			base.Currency =false;
			base.FigureUnit = "M";
		}
	}

	class SNAPT1R1D1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R1D1() 
		{  
			base.ElementID = "30003";
			base.Currency =true;
			base.FigureUnit = "B";
		}
	}
	
	class SNAPT1R1E1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R1E1() 
		{  
			base.ElementID = "60002";
			base.Currency =true;
			base.FigureUnit = "B";
		}
	}

	// Row 2

	class SNAPT1R2B1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R2B1() 
		{  
			base.ElementID = "30706000000";
			base.Currency =false;
			base.FigureUnit = "M";
		}
	}

	class SNAPT1R2C1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R2C1() 
		{  
			base.ElementID = "30708000000";
			base.Currency =false;
			base.FigureUnit = "M";
		}
	}

	class SNAPT1R2D1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R2D1() 
		{  
			base.ElementID = "30003000000";
			base.Currency =true;
			base.FigureUnit = "B";
		}
	}

	class SNAPT1R2E1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R2E1() 
		{  
			base.ElementID = "60002000000";
			base.Currency =true;
			base.FigureUnit = "B";
		}
	}

	//Row 3
	class SNAPT1R3B1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R3B1() 
		{  
			base.ElementID = "30706999999";
			base.Currency =false;
			base.FigureUnit = "M";
		}
	}

	class SNAPT1R3C1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R3C1() 
		{  
			base.ElementID = "30708999999";
			base.Currency =false;
			base.FigureUnit = "M";
		}
	}

	class SNAPT1R3D1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R3D1() 
		{  
			base.ElementID = "30003999999";
			base.Currency =true;
			base.FigureUnit = "B";
		}
	}

	class SNAPT1R3E1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R3E1() 
		{  
			base.ElementID = "60002999999";
			base.Currency =true;
			base.FigureUnit = "B";
		}
	}

	

	// Row 4

	class SNAPT1R4B1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R4B1() 
		{  
			base.ElementID = "30706888888";
			base.Currency =false;
			base.FigureUnit = "Ptg";
		}
	}

	class SNAPT1R4C1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R4C1() 
		{  
			base.ElementID = "30708888888";
			base.Currency =false;
			base.FigureUnit = "Ptg";
		}
	}

	class SNAPT1R4D1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R4D1() 
		{  
			base.ElementID = "30003888888";
			base.Currency =false;
			base.FigureUnit = "Ptg";
		}
	}	

	class SNAPT1R4E1 : HSNAPReportNDBProgram
	{
		// Constructor 
		public SNAPT1R4E1() 
		{  
			base.ElementID = "60002888888";
			base.Currency =false;
			base.FigureUnit = "Ptg";
		}
	}



	// Chart fields

	class A1: HSNAPReportNDBProgram
	{
		// Constructor 
		public A1()
		{		
			base.FigureUnit = "";	
			base.ElementID = "53001,30706,52027";

			base.ChartXAxisWording = "Q";			
			//base.ChartTitle = "Long Term Trends in SNAP Participation, Poverty, and Unemployment"; 
			base.RptChartType = ChartType.LineWithDataMarkers;			
			base.XTitle = "People in Millions";
			base.CLegend = true;
			base.LegendFontSize = 10;
			base.LowerRightRow = 14;
			base.LowerRightColumn = 9;
			base.CTitleSize = 12;
			base.XTitleSize = 9;
			base.YTitleSize = 12;
			base.YTickLable = 5;				
			base.PColor = Color.White;
			base.SortString = "Title";
			base.DataLabelsTextSize = 12;
			base.WhichDT = "";				
		}		
	}
    	

	// Report Visitor
		
	public struct HSNAPReportDataViewSet
	{
		public decimal CellValue;
		public bool nullData;		
	}
	// "Visitor" 

	interface ISNAPVisitor
	{
		void Visit(SNAPElement element);
			
		string GetFigure();
		string GetTableFigure();

	}

	


	abstract class SNAPElement
	{
		public abstract void Accept(ISNAPVisitor visitor);
	}


	

	// "ConcreteElement" 

	class HSNAPReportNDBProgram : SNAPElement
	{
		
		//private string connectionString = System.ConfiguSNAPRation.ConfiguSNAPRationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"];
		private string  elementID;
		private string  sortString, chartTitle, queryAppendix;
		private string  elementIDList;
		private string figureUnit;
		private string chartXAxisWording, whichDT;
		private int  lowerRightRow, lowerRightColumn, plotAreaHeight, plotAreaWidth, plotAreaY;		
		public static string elementList;
		private bool currency;
		private DataView dv;

		private ChartType rptChartType;
		private LabelPositionType rptLabelPositionType;
		private string xTitle, yTitle; 
		private int yTickLable, cTitleSize, yTitleSize, xTitleSize, legendFontSize, dataLabelsTextSize;
		private bool cLegend, datalabelsIsValueShown, datalabelsIsPercentageShown, datalabelsIsCategoryNameShown;
		private Color pColor;

		// Constructor
		public HSNAPReportNDBProgram()
		{
			
		}

		public string GetElementList()
		{
			elementList += elementID + ","; 
			return elementList;
		}		

		// Data Processing functions
		public string GetFigure()
		{
			string processedFigure = "";


			if (!GetWord().nullData)
			{
				if (currency)
				{
					if (figureUnit.ToUpper() == "M")
					{
						processedFigure = String.Format("${0:#,0.0} million", GetWord().CellValue);
						if(elementID.Equals("30706777777"))
						{
							if(GetWord().CellValue>=0)
							{
								processedFigure="an increase of " + processedFigure;
							}
							else
							{
								processedFigure="a decrease of " + processedFigure;
							}
						}
					}

					else if (figureUnit.ToUpper() == "B") 
					{
						processedFigure = String.Format("${0:#,0.0} billion", GetWord().CellValue);
					}
					else if (figureUnit.ToUpper() == "D2")
					{
                      
                      processedFigure = String.Format("${0:#,0.00}", GetWord().CellValue);
					}
					else 
					{
						processedFigure = String.Format("${0:#,0}", GetWord().CellValue);
					}
				}
				else 
				{
					if (figureUnit.ToUpper() == "D2")
					{
						processedFigure = String.Format("{0:#,0.00}", GetWord().CellValue);
					}
					else if (figureUnit.ToUpper() == "PTG") 
					{
						processedFigure = String.Format("{0:#,0.0}%", GetWord().CellValue);
					}
					else if (figureUnit.ToUpper() == "M") 
					{
						processedFigure = String.Format("{0:#,0.0} million", GetWord().CellValue);
						if(elementID.Equals("30706777777"))
						{
							if(GetWord().CellValue>=0)
							{
								processedFigure="an increase of " + processedFigure;
							}
							else
							{
								processedFigure="a decrease of " + processedFigure;
							}
						}
					}  
					else if (figureUnit.ToUpper() == "B") 
					{
						processedFigure = String.Format("{0:#,0.0} billion", GetWord().CellValue);
					}  
					else if(figureUnit.ToUpper()=="PERCENT")
					{
						processedFigure = String.Format("{0:#,0.0} percent", GetWord().CellValue);	
					}					
				}
			}
			else 
			{
				processedFigure = "";
			}
			return processedFigure;
		}

		public HSNAPReportDataViewSet GetWord()
		{
			HSNAPReportDataViewSet HRDVS = new HSNAPReportDataViewSet();

			dv = GetWordDV();

			int dvc = dv.Count;
			if (dvc>0)
			{
				if (dv[0].Row["CellValue"]!=DBNull.Value)
				{
					HRDVS.CellValue = Convert.ToDecimal(dv[0].Row["CellValue"]);
					HRDVS.nullData = false;
				}
				else 
				{
					HRDVS.nullData = true;
				}				
			}
			else 
			{
				HRDVS.nullData = true;		
			}			
			return HRDVS;
		}

		private DataView GetWordDV()
		{
			DataTable dt = NdbSNAPReport.SNAPReportDS.Tables[0];
			DataView dv = dt.DefaultView;
			dv.RowFilter = "ElementID in (" + elementID + ")";
			dv.Sort = sortString;
			return dv;				
		}

		private DataView GetChartDV()
		{
			DataTable dt = NdbSNAPReport.SNAPReportDS.Tables[0];
			
			DataView dv = dt.DefaultView;
					
			dv.RowFilter = "ElementID in (" + elementID + ")";			

			return dv;				
		}
		
		// Chart Processing functions
		
		public virtual MemoryStream GetChart()
		{
			
			DataTable dt = new DataTable();			
			//Instantiating a Workbook object
			Workbook workbook = new Workbook(); 

			//Adding a new worksheet to the Workbook object
			workbook.Worksheets.Add(); 

			//Obtaining the reference of the newly added worksheet by passing its sheet index
			Worksheet worksheet = workbook.Worksheets[0];

			dt=NdbSNAPReport.DSIndPoverty.Tables[0];
			for(int i=0;i<=NdbSNAPReport.iFY-NdbSNAPReport.iStartFY;i++)
			{
              //worksheet.Cells["A"+Convert.ToString(i+1)].PutValue(Convert.ToString(NdbSNAPReport.iStartFY+i).Substring(2,2));
				worksheet.Cells["A"+Convert.ToString(i+1)].PutValue(NdbSNAPReport.iStartFY+i);
			}

			for(int i=0;i<dt.Rows.Count;i++)
			{
                worksheet.Cells["B"+Convert.ToString(i+1)].PutValue(dt.Rows[i][1]);
			}
			dt=NdbSNAPReport.DSSNAPParticipants.Tables[0];
			for(int i=0;i<dt.Rows.Count;i++)
			{
				worksheet.Cells["C"+Convert.ToString(i+1)].PutValue(dt.Rows[i][1]);
			}
			dt=NdbSNAPReport.DSUnemployIndiv.Tables[0];
			for(int i=0;i<dt.Rows.Count;i++)
			{
				worksheet.Cells["D"+Convert.ToString(i+1)].PutValue(dt.Rows[i][1]);
			}
			//int ChartIndex = workbook.Worksheets[0].Charts.Add(ChartType.Column3DClustered, 0, 0,21,10);
			workbook.Worksheets[0].Charts.Add(rptChartType, 0, 0,lowerRightRow,lowerRightColumn);
						
			Chart Ch = workbook.Worksheets[0].Charts[0];			
			Ch.NSeries.Add("B1:D"+(NdbSNAPReport.iFY-NdbSNAPReport.iStartFY+1).ToString(),true);			
			Ch.NSeries.CategoryData = "A1:A" + (NdbSNAPReport.iFY-NdbSNAPReport.iStartFY+1).ToString();			
	        			
			Ch.IsLegendShown = cLegend;
			Ch.Legend.Position=LegendPositionType.Bottom;
			Ch.Legend.TextFont.Size = legendFontSize;			
			Ch.Legend.TextFont.IsBold=true;			
			Ch.CategoryAxis.TickLabels.Font.Size=10;
            Ch.CategoryAxis.TickLabels.Font.IsBold=true;
			Ch.CategoryAxis.TickLabelSpacing =5; 
			Ch.CategoryAxis.TickMarkSpacing = 5; 
			Ch.ValueAxis.TickLabels.Font.Size=10;
			Ch.ValueAxis.TickLabels.Font.IsBold=true;
			//Ch.Legend.TextFont.IsBold=true;
			Ch.PlotArea.Area.ForegroundColor = pColor;
			//Ch.PlotArea.Area.BackgroundColor = Color.White;
			Ch.PlotArea.Border.IsVisible = false;
			Ch.ChartArea.Border.IsVisible = false;
			
			//Ch.Walls.ForegroundColor = Color.LightGray;
			if (rptChartType == ChartType.Pie || rptChartType == ChartType.DoughnutExploded)
			{
				//Set the DataLabels in the chart
				DataLabels datalabels;

				for (int i = 0; i < Ch.NSeries.Count; i++)
				{
					datalabels = Ch.NSeries[i].DataLabels;
					datalabels.Postion = LabelPositionType.OutsideEnd;
					datalabels.IsCategoryNameShown = datalabelsIsCategoryNameShown;
					datalabels.IsValueShown = datalabelsIsValueShown;
					datalabels.IsPercentageShown = datalabelsIsPercentageShown;
					datalabels.IsLegendKeyShown = false; 
					datalabels.TextFont.Size = dataLabelsTextSize;
					datalabels.TextFont.IsBold=true;
					datalabels.IsBubbleSizeShown = true;
				}
				Ch.PlotArea.Height = plotAreaHeight;
				Ch.PlotArea.Width = plotAreaWidth;
				Ch.PlotArea.Y = plotAreaY;
			}
			else if (rptChartType == ChartType.Bar)
			{
				Ch.NSeries[0].DataLabels.IsValueShown = true;
				Ch.NSeries[0].DataLabels.TextFont.Size = dataLabelsTextSize;
				for (int i = 0; i < Ch.NSeries[0].Points.Count; i++)
				{
					Ch.NSeries[0].Points[i].Border.IsVisible = false;
					Ch.NSeries[0].Points[i].Area.ForegroundColor = System.Drawing.Color.SteelBlue;
				}
			      
				Ch.ValueAxis.TickLabels.Number = yTickLable;
				Ch.ValueAxis.TickLabels.Font.Size = 7;
				Ch.ValueAxis.MajorGridLines.IsVisible = false;
								
			
				Ch.CategoryAxis.TickLabels.Font.Size = 7;
				Ch.CategoryAxis.IsPlotOrderReversed = true;

				Title valTitle = Ch.ValueAxis.Title;
				valTitle.Text = yTitle;
				valTitle.TextFont.Size = yTitleSize;
				valTitle.TextFont.IsBold = true;		
				valTitle.Border.IsVisible = false;
				valTitle.TextDirection = TextDirectionType.LeftToRight;
				valTitle.Rotation = 0;
			
            
            
				Title catTitle = Ch.CategoryAxis.Title;  
				catTitle.Text = xTitle;
				catTitle.TextFont.Size = xTitleSize;
				catTitle.TextFont.IsBold = true;
				catTitle.Border.IsVisible = false;
				catTitle.Rotation = 90;

			}
			else if(rptChartType==ChartType.LineWithDataMarkers)
			{
				
				Ch.ChartArea.Border.IsVisible=false;				
				Ch.NSeries[0].Name="Individuals in Poverty";
				Ch.NSeries[0].DataLabels.TextFont.Size=dataLabelsTextSize;				
				Ch.NSeries[0].Line.Color=Color.FromArgb(198,0,0);
				Ch.NSeries[0].MarkerStyle=ChartMarkerType.SquareX;

				Ch.NSeries[0].MarkerBackgroundColor = Color.FromArgb(198,0,0);
				Ch.NSeries[0].MarkerForegroundColor = Color.Lime;
				Ch.NSeries[0].MarkerSize = 5;	

				Ch.NSeries[1].Name="SNAP Participants";
				Ch.NSeries[1].DataLabels.TextFont.Size=dataLabelsTextSize;                
                Ch.NSeries[1].Line.Color=Color.FromArgb(83,166,0);
				Ch.NSeries[1].MarkerStyle=ChartMarkerType.SquareX;
				Ch.NSeries[1].MarkerBackgroundColor = Color.FromArgb(83,166,0);
				Ch.NSeries[1].MarkerForegroundColor = Color.Lime;
				Ch.NSeries[1].MarkerSize = 5;	

				Ch.NSeries[2].Name="Unemployed Individuals";
				Ch.NSeries[2].DataLabels.TextFont.Size=dataLabelsTextSize;				
                Ch.NSeries[2].Line.Color=Color.FromArgb(0,85,170);
				Ch.NSeries[2].MarkerStyle=ChartMarkerType.SquareX;
				Ch.NSeries[2].MarkerBackgroundColor = Color.FromArgb(0,85,170);
				Ch.NSeries[2].MarkerForegroundColor = Color.Lime;
				Ch.NSeries[2].MarkerSize = 5;	

				Title catTitle = Ch.ValueAxis.Title;  
				catTitle.Text = xTitle;
				catTitle.TextFont.Size = xTitleSize;
				catTitle.TextFont.IsBold = true;
				catTitle.Border.IsVisible = false;
				catTitle.Rotation = 90;
			}

			MemoryStream ms = new MemoryStream();
			Ch.ToImage(ms, ImageFormat.Emf);			
			return ms;
		}
		
		// chart related properties

		public ChartType RptChartType
		{
			get{ return rptChartType; }
			set{ rptChartType = value; }
		}

		public string ChartTitle
		{
			get{ return chartTitle; }
			set{ chartTitle = value; }
		}

		public string XTitle
		{
			get{ return xTitle; }
			set{ xTitle = value; }
		}

		public string YTitle
		{
			get{ return yTitle; }
			set{ yTitle = value; }
		}

		public int YTickLable
		{
			get{ return yTickLable; }
			set{ yTickLable = value; }
		}

		public int XTitleSize
		{
			get{ return xTitleSize; }
			set{ xTitleSize = value; }
		}

		public int YTitleSize
		{
			get{ return yTitleSize; }
			set{ yTitleSize = value; }
		}

		public int CTitleSize
		{
			get{ return cTitleSize; }
			set{ cTitleSize = value; }
		}

		public bool CLegend
		{
			get{ return cLegend; }
			set{ cLegend = value; }
		}

		public Color PColor
		{
			get{ return pColor; }
			set{ pColor = value; }
		}

		public string ChartXAxisWording
		{
			get{ return chartXAxisWording; }
			set{ chartXAxisWording = value; }
		}

		public string WhichDT
		{
			get{ return whichDT; }
			set{ whichDT = value; }
		}

		public int LowerRightRow
		{
			get{ return lowerRightRow; }
			set{ lowerRightRow = value; }
		}

		public int LowerRightColumn
		{
			get{ return lowerRightColumn; }
			set{ lowerRightColumn = value; }
		}

		public int PlotAreaHeight
		{
			get{ return plotAreaHeight; }
			set{ plotAreaHeight = value; }
		}

		public int PlotAreaWidth
		{
			get{ return plotAreaWidth; }
			set{ plotAreaWidth = value; }
		}

		public int PlotAreaY
		{
			get{ return plotAreaY; }
			set{ plotAreaY = value; }
		}
		public LabelPositionType RptLabelPositionType
		{
			get{ return rptLabelPositionType; }
			set{ rptLabelPositionType = value; }
		}
		public bool DatalabelsIsValueShown
		{
			get{ return datalabelsIsValueShown; }
			set{ datalabelsIsValueShown = value; }
		}
		public bool DatalabelsIsPercentageShown
		{
			get{ return datalabelsIsPercentageShown; }
			set{ datalabelsIsPercentageShown = value; }
		}

		public int LegendFontSize
		{
			get{ return legendFontSize; }
			set{ legendFontSize = value; }
		}

		public bool DatalabelsIsCategoryNameShown
		{
			get{ return datalabelsIsCategoryNameShown; }
			set{ datalabelsIsCategoryNameShown = value; }
		}

		public int DataLabelsTextSize
		{
			get{ return dataLabelsTextSize; }
			set{ dataLabelsTextSize = value; }
		}

	
		
		// word related properties
		public string SortString
		{
			get{ return sortString; }
			set{ sortString = value; }
		}
		public bool Currency
		{
			get{ return currency; }
			set{ currency = value; }
		}

		public string FigureUnit
		{
			get{ return figureUnit; }
			set{ figureUnit = value; }
		}
		

		// data related properties		

		public string ElementID
		{
			get{ return elementID; }
			set{ elementID = value; }
		}

		public string ElementIDList
		{
			get{ return elementIDList; }
			set{ elementIDList = value; }
		}	

		
		

		public string QueryAppendix
		{
			get{ return queryAppendix; }
			set{ queryAppendix = value; }
		}

		public override void Accept(ISNAPVisitor visitor)
		{
			visitor.Visit(this);
		}			
		
		public string GetFigureUnit()
		{
			if (figureUnit != null)
			{
				return figureUnit.ToUpper();
			}
			else 
			{
				return "";
			}
			
		}
		public string TurnFirstToUpper(string input)
		{
			string temp = input.Substring(0,1);
			return temp.ToUpper() + input.Remove(0,1);
		}


		
	}
	
}
