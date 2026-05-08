/*
 * EARSFact
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbEARSFact.cs 2     6/05/13 12:03p Jshi $
 * EARS Fact Sheet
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
	/// Summary description for NdbEARSFact.
	/// </summary>
	public class NdbEARSFact: NdbReportWord
	{	
		public HttpResponse response;

		public static DataSet EFactReportDS;
		public static string factTemplateFileName, factTemplateOutputFileName, factOutputFileNamePrefix;
		public static string SNAPEDContact, SNAPEDAddress, IAsContact;

		public static string previousFY, currentFY, currentLocation, currentLocationStr, currentLocationShort;
		
		public static ArrayList elementTitleList;

		public static DataTable mappingDT;

		public NdbEARSFact()
		{
			//
			// TODO: Add constructor logic here
			//			
			Aspose.Words.License licenseWords = new Aspose.Words.License();
			Aspose.Cells.License licenseCells = new Aspose.Cells.License();

			string LicenseDir = HttpContext.Current.Request.MapPath(@"../Components/Common/Aspose.Total.lic");
			licenseWords.SetLicense(LicenseDir);			
			licenseCells.SetLicense(LicenseDir);
		}

		public override Document GenerateWordDocument() 
		{
			EFactReport EFRpt = new EFactReport();
			#region define variables
			currentFY = this.TimeIn.Split(new Char[]{','})[0];
			currentLocation = this.LocationIn.Split(new Char[]{','})[0];
			
			EFRpt.SetReport();
					
			#endregion
			
			ReportDirector rd = new ReportDirector();
			IReportBuilder rb;
			
			rb = new Builder_Fact_Report();
			
			return rd.BuildReport(rb);					
		}

		protected override void GetTimeList() 
		{		
			

		}

		protected override void GetLocationList() 
		{			
		}
	}

	struct EFactReport 
	{   
		#region declare variables		
		public string outputFileName, templateFile;		
		public string  reportName; 
		#endregion

		#region functions to set report variables
		public void SetReport()
		{
			reportName = "EARSFact";
			NdbEARSFact.factTemplateFileName = HttpContext.Current.Request.MapPath(".") + "/template/EARSFact.docx";
			if (NdbEARSFact.currentLocation == "0")
			{
				GetUSDetail();
			}
			else if (Convert.ToInt32(NdbEARSFact.currentLocation)<0)
			{
				GetRegionDetail();
			}
			else 
			{
				GetIADetail();
			}
			
			NdbEARSFact.mappingDT = GenerateMappingDataTable(PopulateMappingIDArray(GetElementTitle()));			
		}

		
		private static string GetIADetailSQL()
		{
			
			return @"select * from tstate s left outer join (SELECT
					P.NAME PARENTNAME, 
					P.ADDRESS1 PARENTADDRESS1, 
					P.ADDRESS2 PARENTADDRESS2,
					P.ADDRESS3 PARENTADDRESS3,
					P.ADDRESS4 PARENTADDRESS4,
					P.CITY PARENTCITY,
					P.STATE PARENTSTATE,
					P.ZIP PARENTZIP,
					P.PHONENUMBER PARENTPHONENUMBER,
					P.FAXNUMBER PARENTFAXNUMBER,
					P.StateId,
					A.NAME as IAName, 
					A.ADDRESS1, 
					A.ADDRESS2,
					A.ADDRESS3,
					A.ADDRESS4,
					A.CITY,
					A.STATE,
					A.ZIP,
					A.PHONENUMBER,
					A.FAXNUMBER,
					S.NAME STATENAME,
					S.SHORTNAME STATESHORTNAME,
					R.NAME REGIONNAME,
					R.SHORTNAME REGIONSHORTNAME

					FROM 
					TAGENCY A INNER JOIN TAGENCY P ON A.AGENCYPARENT = P.AGENCYID INNER JOIN TAGENCY_PROGRAM_FORM APF 
					ON APF.AGENCYID = A.AGENCYID INNER JOIN TSTATE S 
					ON A.STATEID=S.STATEID
					INNER JOIN TREGION R ON R.REGIONID = S.REGIONID
					WHERE APF.FORMID ='759' AND PROGRAMID = 'SNAP-ED') as T on S.StateId = T.StateId
					WHERE S.STATEID =" + NdbEARSFact.currentLocation;
		}

		private static string GetRegionDetailSQL()
		{			
			return @"SELECT NAME,
					SHORTNAME,
					ADDRESS1,
					ADDRESS2,
					ADDRESS3,
					ADDRESS4, 
					CITY,
					STATE,
					ZIP,
					PHONENUMBER,
					FAXNUMBER										
					FROM TREGION 
					WHERE REGIONID = " + NdbEARSFact.currentLocation;
		}

		private void GetIADetail()
		{
			string parentName="", parentAddress1, parentAddress2, parentAddress3, parentAddress4;
			string parentCity, parentState, parentZip, parentPhone, parentFax;
			string IAName, IAAddress1, IAAddress2, IAAddress3, IAAddress4;
			string IACity, IAState, IAZip, IAPhone, IAFax;
			string stateName="", stateShortName="", regionName="", regionShortName="";
			string parentAgency="", IAgency="";
			
			string x = NdbConfiguration.ConnectionString;
			DataSet ds = SqlAccess.ExecuteDataset(x, CommandType.Text, GetIADetailSQL());
			DataTable dtIAs = ds.Tables[0];
			for (int index = 0; index < dtIAs.Rows.Count; index++)
			{

				if (index ==0) 
				{
					parentName = dtIAs.Rows[0]["PARENTNAME"].ToString();
					parentAddress1 = dtIAs.Rows[0]["PARENTADDRESS1"].ToString();
					parentAddress2 = dtIAs.Rows[0]["PARENTADDRESS2"].ToString();
					parentAddress3 = dtIAs.Rows[0]["PARENTADDRESS3"].ToString();
					parentAddress4 = dtIAs.Rows[0]["PARENTADDRESS4"].ToString();
					parentCity = dtIAs.Rows[0]["PARENTCITY"].ToString();
					parentState = dtIAs.Rows[0]["PARENTSTATE"].ToString();
					parentZip = dtIAs.Rows[0]["PARENTZIP"].ToString();
					parentPhone = dtIAs.Rows[0]["PARENTPHONENUMBER"].ToString();
					parentFax = dtIAs.Rows[0]["PARENTFAXNUMBER"].ToString();
					stateName = dtIAs.Rows[0]["NAME"].ToString();
					stateShortName = dtIAs.Rows[0]["SHORTNAME"].ToString();
					regionName = dtIAs.Rows[0]["REGIONNAME"].ToString();
					regionShortName = dtIAs.Rows[0]["REGIONSHORTNAME"].ToString();
					parentAgency = OrganizeAgency(parentAddress1, parentAddress2, parentAddress3, parentAddress4, 
			parentCity, parentState, parentZip, parentPhone, parentFax); 
				}
				
				IAName = dtIAs.Rows[index]["IANAME"].ToString();
				IAAddress1 = dtIAs.Rows[index]["ADDRESS1"].ToString();
				IAAddress2 = dtIAs.Rows[index]["ADDRESS2"].ToString();
				IAAddress3 = dtIAs.Rows[index]["ADDRESS3"].ToString();
				IAAddress4 = dtIAs.Rows[index]["ADDRESS4"].ToString();
				IACity = dtIAs.Rows[index]["CITY"].ToString();
				IAState = dtIAs.Rows[index]["STATE"].ToString();
				IAZip = dtIAs.Rows[index]["ZIP"].ToString();
				IAPhone = dtIAs.Rows[index]["PHONENUMBER"].ToString();
				IAFax = dtIAs.Rows[index]["FAXNUMBER"].ToString();

				IAgency = IAgency + Environment.NewLine + Environment.NewLine + IAName + Environment.NewLine + OrganizeAgency(IAAddress1, IAAddress2, IAAddress3, IAAddress4, 
					IACity, IAState, IAZip, IAPhone, IAFax); 	
				
			}
			NdbEARSFact.SNAPEDContact = parentName;
			NdbEARSFact.SNAPEDAddress = ProperCase(parentAgency);
			NdbEARSFact.IAsContact = ProperCase(IAgency);

			NdbEARSFact.currentLocationStr = stateName;
			NdbEARSFact.currentLocationShort = stateShortName;
			
			
		}

		private void GetRegionDetail()
		{
			string ReName, ReShortName, ReAddress1, ReAddress2, ReAddress3, ReAddress4;
			string ReCity, ReState, ReZip, RePhone, ReFax, ReContact;
			
			string x = NdbConfiguration.ConnectionString;
			DataSet ds = SqlAccess.ExecuteDataset(x, CommandType.Text, GetRegionDetailSQL());
			DataTable dtRes = ds.Tables[0];
			
			ReName = dtRes.Rows[0]["NAME"].ToString();
			ReShortName = dtRes.Rows[0]["SHORTNAME"].ToString();
			ReAddress1 = dtRes.Rows[0]["ADDRESS1"].ToString();
			ReAddress2 = dtRes.Rows[0]["ADDRESS2"].ToString();
			ReAddress3 = dtRes.Rows[0]["ADDRESS3"].ToString();
			ReAddress4 = dtRes.Rows[0]["ADDRESS4"].ToString();
			ReCity = dtRes.Rows[0]["CITY"].ToString();
			ReState = dtRes.Rows[0]["STATE"].ToString();
			ReZip = dtRes.Rows[0]["ZIP"].ToString();
			RePhone = dtRes.Rows[0]["PHONENUMBER"].ToString();
			ReFax = dtRes.Rows[0]["FAXNUMBER"].ToString();
			ReContact = OrganizeAgency(ReAddress1, ReAddress2, ReAddress3, ReAddress4, 
				ReCity, ReState, ReZip, RePhone, ReFax); 		
				
			NdbEARSFact.SNAPEDContact=ReName;
			NdbEARSFact.SNAPEDAddress = ReContact;	
			NdbEARSFact.currentLocationStr = ReShortName;
			NdbEARSFact.currentLocationShort = ReShortName;
			NdbEARSFact.IAsContact = "";
			
		}

		private void GetUSDetail()
		{
			string USName, USShortName, USAddress1, USAddress2, USAddress3, USAddress4;
			string USCity, USState, USZip, USPhone, USFax, USContact;
			
			USName = "FNS HEADQUARTERS";
			USShortName = "US";
			USAddress1 = "3101 Park Center Drive, Room 500";
			USAddress2 = "";
			USAddress3 = "";
			USAddress4 = "";
			USCity = "Alexandria";
			USState = "VA";
			USZip = "223021500";
			USPhone = "7033052680";
			USFax = "7033052420";
			USContact = OrganizeAgency(USAddress1, USAddress2, USAddress3, USAddress4, 
				USCity, USState, USZip, USPhone, USFax); 		
				
			NdbEARSFact.SNAPEDContact=USName;
			NdbEARSFact.SNAPEDAddress = USContact;	
			NdbEARSFact.currentLocationStr = USShortName;
			NdbEARSFact.currentLocationShort = USShortName;
			NdbEARSFact.IAsContact = "";
			
		}

		private string OrganizeAgency(string Address1, string Address2, string Address3, string Address4, 
			string City, string State, string Zip, string Phone, string Fax)
		{
			string IA;

			IA = Address1;
			if (Address2.Trim().Length>0)
			{
				IA = IA + " " + Address2;
			}
			if (Address3.Trim().Length>0)
			{
				IA = IA + " " + Address3;
			}
			if (Address4.Trim().Length>0)
			{
				IA = IA + " " + Address4;
			}
			if (Zip.Length > 5)
			{
				Zip = Zip.Substring(0,5) + "-" + Zip.Substring(Zip.Length-4,4);
			}
			IA = Environment.NewLine + IA + Environment.NewLine + City + ", " + State + " " + Zip;
			if (Phone.Trim().Length>0)
			{
				IA = IA + Environment.NewLine + "Phone: " + Phone.Substring(0,3) + "-" + Phone.Substring(3,3) + "-" +Phone.Substring(6,4);
			}
			if (Fax.Trim().Length>0)
			{
				IA = IA + Environment.NewLine + "Fax: " + Fax.Substring(0,3) + "-" + Fax.Substring(3,3) + "-" +Fax.Substring(6,4);
			}
			return IA;
		}

		private ArrayList GetElementTitle()
		{
			ArrayList ETList = new ArrayList();
			#region Chart 1 Element Title
			ETList.Add("75510,SNAP Actual");
			ETList.Add("75509,SNAP Estimated");
			ETList.Add("75520,Others Actual");
			ETList.Add("75519,Others Estimated");
			#endregion
			#region Chart 3 Element Title
			ETList.Add("7557375574,American Indian or Alaska Native");
			ETList.Add("7558575586,Black or African American");
			ETList.Add("7557975580,Asian");
			ETList.Add("7559775598,White");
			ETList.Add("7559175592,Native Hawaiian or Other Pacific Islander");
			ETList.Add("7560475627,Individuals Reporting Multiple Races");
			#endregion
			#region Chart 4 Element Title
			ETList.Add("75078,Adult Education & Job Training Sites");
			ETList.Add("75079,Adult Rehabilitation Centers");
			ETList.Add("75091,Churches");
			ETList.Add("75081,Community Centers");
			ETList.Add("75082,Elderly Service Sites");
			ETList.Add("75083,Emergency Food Assistance Sites");
			ETList.Add("75084,Extension Offices");
			ETList.Add("75085,Farmers' Markets");
			ETList.Add("75086,Food Stamp Offices");
			ETList.Add("75087,Food Stores");
			ETList.Add("75094,Head Start Programs");
			ETList.Add("75089,Homes");
			ETList.Add("75090,Libraries");
			ETList.Add("75095,Other Youth Education Sites");
			ETList.Add("75092,Public/Community Health Centers");
			ETList.Add("75088,Public Housing");
			ETList.Add("75093,Schools - students (K-12)");
			ETList.Add("75095,Schools - adults/parents");
			ETList.Add("75096,Shelters");
			ETList.Add("75097,WIC programs");
			ETList.Add("75080,Worksites");
			ETList.Add("7509875101,Others");
			#endregion

			return ETList;
		}

		private ArrayList mappingIDCellArray(long elementId, string title)
		{
			ArrayList mappingIDCellArray = new ArrayList();
			mappingIDCellArray.Add(elementId);
			mappingIDCellArray.Add(title);
			return mappingIDCellArray;			
		}

		private ArrayList PopulateMappingIDArray(ArrayList ElementTitleList)
		{
			ArrayList PMappingIDArray = new ArrayList();
			char[] splitter  = {','};
			long elementID;
			string title;
			string [] ElementString;
                
			for (int i = 0; i < ElementTitleList.Count; i++)
			{			
				ElementString =ElementTitleList[i].ToString().Split(splitter);
				elementID = Convert.ToInt64(ElementTitleList[i].ToString().Split(splitter)[0]);
				title = ElementTitleList[i].ToString().Split(splitter)[1];
				PMappingIDArray.Add(mappingIDCellArray(elementID,title));				
			}
			return PMappingIDArray;
		}

		private DataTable GenerateMappingDataTable(ArrayList MappingIDArray)
		{
			DataTable mappingDT = new DataTable("MappingTable");
			
			mappingDT.Columns.Add(new DataColumn("ElementID", Type.GetType("System.String")));
			mappingDT.Columns.Add(new DataColumn("Title", Type.GetType("System.String")));
				
			foreach (ArrayList innerList in MappingIDArray)
			{
				DataRow dr = mappingDT.NewRow();
					
				dr["ElementID"] = innerList[0];
				dr["Title"] = innerList[1].ToString();
				mappingDT.Rows.Add(dr);				     			
			}
			return mappingDT;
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
 
		#endregion			
	}

	#region EARS Fact Report Builder
	class ReportDirector
	{		
		// Builder uses a complex series of steps
		public Document BuildReport(IReportBuilder builder)
		{
			builder.OpenFile();
			builder.GetDataSet();
			builder.MergeWord();
			builder.MergeChart();
			return builder.SaveFile();
		}		
	}

	interface IReportBuilder
	{		
		void OpenFile();
		void GetDataSet();
		void MergeWord();
		void MergeChart();
		Document SaveFile();		
	}


	class Builder_Fact_Report: IReportBuilder
	{
		//EFactReport EFRpt = new EFactReport();
			
		Document doc; 
		string [] fieldNames = new string[] {""};			
		object[] fieldValues = new object[1];
		public void OpenFile()
		{
			FileDirector fd = new FileDirector();
			IFileBuilder fb;
			fb = new Builder_Fact_File();
			//EFRpt = 
			fd.OpenSaveReport(fb);
			doc = new Document(NdbEARSFact.factTemplateFileName);
		}
		public void GetDataSet()
		{
			DataSetDirector dd = new DataSetDirector();
			IDataSetBuilder db;
			db = new Builder_Fact_DataSet();
			NdbEARSFact.EFactReportDS = dd.GenerateDataSet(db);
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
			return doc;
			//doc.Save(EFRpt.outputFileName, SaveFormat.Doc, SaveType.OpenInWord, EFReportConfiguration.response);
		}

		private void GetFactReportWordInfo(object sender, MergeFieldEventArgs e)
		{
			WordDirector wd = new WordDirector();
			IWordBuilder wb = new Builder_Fact_Word(e.FieldName.ToString());
			e.Text = wd.GenerateWord(wb);		
		}
		private void GetFactReportChartInfo(object sender, MergeImageFieldEventArgs e)
		{
			ChartDirector cd = new ChartDirector();			
			IChartBuilder cb = new Builder_Fact_Chart(e.FieldName.ToString());
			e.ImageStream = cd.GenerateChart(cb);
		}		
	}

	#region Build File
	class FileDirector
	{
		public EFactReport OpenSaveReport(IFileBuilder builder)
		{
			return builder.FileIt();
		}		
	}

	interface IFileBuilder
	{		
		EFactReport FileIt();		
	}

	class Builder_Fact_File: IFileBuilder
	{
		EFactReport EFRpt = new EFactReport();
		
		public EFactReport FileIt()
		{
			iReportFactory HRFactory = new EFReport_Fact();
			iProduct_Template EFReport_Template = HRFactory.GetReportTemplate();
			iProduct_OutputFile EFReport_OutputFile = HRFactory.GetOutputFile();			
			EFRpt.outputFileName = EFReport_OutputFile.DoIt();
			EFRpt.templateFile = EFReport_Template.DoIt();						
			return EFRpt;
		}
		
	}	

	#endregion
	#region Build Chart
	class ChartDirector
	{
		public MemoryStream GenerateChart(IChartBuilder builder)
		{
			return builder.ChartIt();
		}		
	}

	interface IChartBuilder
	{		
		MemoryStream ChartIt();		
	}

	class Builder_Fact_Chart: IChartBuilder
	{
		protected string fn;
		public Builder_Fact_Chart(string fieldName)
		{
			this.fn = fieldName;
		}
		public MemoryStream ChartIt()
		{
			iReportFactory HRFactory = new EFReport_Fact();
			iProduct_Chart EFReport_Chart = HRFactory.GetReportChart();
			MemoryStream ms = EFReport_Chart.DoIt(fn);			
			return ms;
		}		
	}	
	#endregion
	#region Build Word
	class WordDirector
	{
		public string GenerateWord(IWordBuilder builder)
		{
			return builder.WordIt();
		}		
	}

	interface IWordBuilder
	{		
		string WordIt();		
	}

	class Builder_Fact_Word: IWordBuilder
	{
		protected string fn;

		public Builder_Fact_Word(string fieldName)
		{
			this.fn = fieldName;
		}
		public EFactReport FileIt()
		{
			return new EFactReport();
		}
		public MemoryStream ChartIt()
		{
			return new MemoryStream();
		}
		public string WordIt()
		{
			iReportFactory HRFactory = new EFReport_Fact();
			iProduct_Word EFReport_Word = HRFactory.GetReportWord();
			return EFReport_Word.DoIt(fn);		
		}
		public DataSet GetEFReportDataSet()
		{
			return new DataSet();
		}
	}	
	#endregion
	#region Build DataSet
	class DataSetDirector
	{
		public DataSet GenerateDataSet(IDataSetBuilder builder)
		{
			return builder.GetEFReportDataSet();
		}
	}

	interface IDataSetBuilder
	{		
		DataSet GetEFReportDataSet();
	}
	class Builder_Fact_DataSet: IDataSetBuilder
	{
		public DataSet GetEFReportDataSet()
		{
			iReportFactory HRFactory = new EFReport_Fact();
			iProduct_DataSet EFReport_DataSet = HRFactory.GetReportDataSet();			
			return EFReport_DataSet.DoIt("Monthly");
		}
	}	

	#endregion
	#endregion

	#region EARS Fact Report Factory
	interface iReportFactory
	{
		iProduct_DataSet GetReportDataSet();
		iProduct_Chart GetReportChart();
		iProduct_Word GetReportWord();
		iProduct_Template GetReportTemplate();
		iProduct_OutputFile GetOutputFile();
	}
	//This class is responsible for creating objects of the class EFReport_Monthly for Monthly Hightlights..
	class EFReport_Fact :iReportFactory
	{
		public iProduct_DataSet GetReportDataSet()
		{
			return new Fact_Report_DataSet(); 
		}
		
		public iProduct_Chart GetReportChart()
		{
			return new Fact_Report_Chart(); 
		}
		public iProduct_Word GetReportWord()
		{
			return new Fact_Report_Word(); 
		}
		public iProduct_Template GetReportTemplate()
		{
			return new Fact_Report_Template(); 
		}
		public iProduct_OutputFile GetOutputFile()
		{
			return new Fact_Report_OutputFile(); 
		}
	}	
	
	interface iProduct_DataSet
	{
		DataSet DoIt(string fieldName);
	}
	interface iProduct_Chart
	{
		MemoryStream DoIt(string fieldName);
	}
	interface iProduct_Word
	{
		string DoIt(string fieldName);
	}
	interface iProduct_Template
	{
		string DoIt();
	}
	interface iProduct_OutputFile
	{
		string DoIt();
	}
	
	class Fact_Report_DataSet : iProduct_DataSet
	{
		public DataSet DoIt(string fieldName)
		{
		
			EFReportDataSetFactory HRDataSetFactory = new EFReportDataSetFactory();
			//Decides which object must create.
		
			iDataSet HRDS = HRDataSetFactory.GetDataSet(fieldName);
			
			return HRDS.GetReportDataSet();
		}
	}
	
	class Fact_Report_Chart : iProduct_Chart
	{
		public MemoryStream DoIt(string fieldName)
		{		
			EFReportChartFactory HRChartFactory = new EFReportChartFactory();				
			iChart HRChart = HRChartFactory.GetChart(fieldName);			
			return HRChart.GetReportChart();
		}
	} 	
	class Fact_Report_Word : iProduct_Word
	{
		public string DoIt(string fieldName)
		{			
			EFReportWordFactory HRWordFactory = new EFReportWordFactory();			
			iWord HRWord = HRWordFactory.GetWord(fieldName);			
			return HRWord.GetReportWord();
		}
	} 	
	class Fact_Report_Template : iProduct_Template
	{
		public string DoIt()
		{
			return NdbEARSFact.factTemplateFileName;
		}
	} 	

	class Fact_Report_OutputFile : iProduct_OutputFile
	{
		public string DoIt()
		{
			return NdbEARSFact.factOutputFileNamePrefix + NdbEARSFact.factTemplateOutputFileName;
		}
	} 
	#endregion

	#region EARS Fact Report Word Factory
	class EFReportWordFactory
	{
		public iWord GetWord(string fieldName)
		{
			iWord HWord = null;
			
			string ClassName = "Ndb8.Business.HWord_" + fieldName;
			
			HWord = (iWord)System.Reflection.Assembly.Load("Ndb8").CreateInstance(ClassName);
			
			return HWord;
		}
	}
	interface iWord
	{
		string GetReportWord();
	}

	#region Common fields classes

	class HWord_EFReportTime : iWord
	{
		public string GetReportWord()
		{
			return NdbEARSFact.currentFY;
		}
	}

	class HWord_EFReportLocation : iWord
	{
		public string GetReportWord()
		{
			return NdbEARSFact.currentLocationStr;
		}
	}

	class HWord_SNAPEdContact : iWord
	{
		public string GetReportWord()
		{
			return NdbEARSFact.SNAPEDContact;
		}
	}

	class HWord_SNAPEDAddress : iWord
	{
		public string GetReportWord()
		{
			return NdbEARSFact.SNAPEDAddress;
		}
	}

	class HWord_IAsContact : iWord
	{
		public string GetReportWord()
		{
			return NdbEARSFact.IAsContact;
		}
	}	

	class HWord_TotalApprovedFunds : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new TotalApprovedFunds();
			return p.GetFigure();
		}
	}

	class HWord_Ratio : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new Ratio();
			return p.GetFigure();
		}
	}
	#endregion
	
	#region TABLES
	#region TABLE 1
	class HWord_T1R1C1 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T1R1C1();
			return p.GetFigure();
		}
	}

	class HWord_T1R2C1 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T1R2C1();
			return p.GetFigure();
		}
	}

	class HWord_T1R3C1 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T1R3C1();
			return p.GetFigure();
		}
	}

	#endregion

	#region TABLE 2
	class HWord_T2R1C1 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T2R1C1();
			return p.GetFigure();
		}
	}

	class HWord_T2R1C2 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T2R1C2();
			return p.GetFigure();
		}
	}

	class HWord_T2R1C3 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T2R1C3();
			return p.GetFigure();
		}
	}

	class HWord_T2R1C4 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T2R1C4();
			return p.GetFigure();
		}
	}

	class HWord_T2R2C1 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T2R2C1();
			return p.GetFigure();
		}
	}

	class HWord_T2R2C2 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T2R2C2();
			return p.GetFigure();
		}
	}

	class HWord_T2R2C3 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T2R2C3();
			return p.GetFigure();
		}
	}

	class HWord_T2R2C4 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T2R2C4();
			return p.GetFigure();
		}
	}

	#endregion

	#region TABLE 3
	class HWord_T3R1C1 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T3R1C1();
			return p.GetFigure();
		}
	}

	class HWord_T3R1C2 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T3R1C2();
			return p.GetFigure();
		}
	}

	class HWord_T3R1C3 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T3R1C3();
			return p.GetFigure();
		}
	}

	class HWord_T3R2C1 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T3R2C1();
			return p.GetFigure();
		}
	}

	class HWord_T3R2C2 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T3R2C2();
			return p.GetFigure();
		}
	}

	class HWord_T3R2C3 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T3R2C3();
			return p.GetFigure();
		}
	}

	#endregion

	#region TABLE 4
	class HWord_T4R1C1 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T4R1C1();
			return p.GetFigure();
		}
	}

	class HWord_T4R1C2 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T4R1C2();
			return p.GetFigure();
		}
	}

	class HWord_T4R1C3 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T4R1C3();
			return p.GetFigure();
		}
	}

	class HWord_T4R2C1 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T4R2C1();
			return p.GetFigure();
		}
	}

	class HWord_T4R2C2 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T4R2C2();
			return p.GetFigure();
		}
	}

	class HWord_T4R2C3 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T4R2C3();
			return p.GetFigure();
		}
	}

	class HWord_T4R3C1 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T4R3C1();
			return p.GetFigure();
		}
	}

	class HWord_T4R3C2 : iWord
	{
		public string GetReportWord()
		{			
			HReportNDBProgram p = new T4R3C2();
			return p.GetFigure();
		}
	}

	class HWord_T4R3C3 : iWord
	{
		public string GetReportWord()
		{
			HReportNDBProgram p = new T4R3C3();
			return p.GetFigure();
		}
	}

	#endregion

	#endregion

	#endregion

	#region EARS Fact Report Chart Factory
	class EFReportChartFactory
	{
		public iChart GetChart(string fieldName)
		{
			
			iChart HChart = null;

			string ClassName = "Ndb8.Business.HChart_" + fieldName;

			HChart = (iChart)System.Reflection.Assembly.Load("Ndb8").CreateInstance(ClassName);
			
			return HChart;
		}
	}
	interface iChart
	{
		MemoryStream GetReportChart();
	}
	
	class HChart_State : iChart
	{
		public MemoryStream GetReportChart()
		{
			string imagePath ="";
			if (NdbEARSFact.currentLocationShort=="US" || Convert.ToInt32(NdbEARSFact.currentLocation) >= 60)
			{
				imagePath = HttpContext.Current.Request.MapPath("..") + "/images/states/US.jpg";
			}
			else //if (Convert.ToInt32(NdbEARSFact.currentLocation) >0 && Convert.ToInt32(NdbEARSFact.currentLocation) < 60 )
			{
				imagePath = HttpContext.Current.Request.MapPath("..") + "/images/states/" + NdbEARSFact.currentLocationShort + ".wmf";
				if (!File.Exists(imagePath))
				{
					imagePath = HttpContext.Current.Request.MapPath("..") + "/images/states/" + NdbEARSFact.currentLocationShort + ".jpg";
				}

			}			
			/*else
			{
				imagePath = HttpContext.Current.Request.MapPath("..") + "/images/states/" + NdbEARSFact.currentLocationShort + ".jpg";
			}*/
			System.Drawing.Image img = System.Drawing.Image.FromFile(imagePath);
			
			
			MemoryStream ms = new MemoryStream();
			//Ch.ToImage(ms, ImageFormat.Emf);
			//Size newSize = new Size(250,400);

			img = ResizeImage(img, 120);

			//img = ResizeImageHighResolution(img, newSize);

			img.Save(ms, ImageFormat.Png);
			return ms;
			
		}

		private System.Drawing.Image ResizeImage(System.Drawing.Image sourceImage, int targetWidth)
		{

			float ratioWidth = (float)targetWidth / sourceImage.Width;

			/*float ratioHeight = (float)sourceImage.Height / targetHeight;
			if (ratioWidth > ratioHeight)
			{
				targetHeight = (int)(targetHeight * (ratioHeight / ratioWidth));
			}
			else
			{
				if (ratioWidth < ratioHeight)
				{
					targetWidth = (int)(targetWidth * (ratioWidth / ratioHeight));
				}
			}
			*/
			int targetHeight = (int)(sourceImage.Height *ratioWidth);

			System.Drawing.Image outputImage = sourceImage.GetThumbnailImage(targetWidth, targetHeight, null, new IntPtr());

			return outputImage;

		}

		private Bitmap ResizeImageHighResolution(System.Drawing.Image  mg, Size newSize)
		{
			double ratio = 0d;
			double myThumbWidth = 0d;
			double myThumbHeight = 0d;
			int x = 0;
			int y = 0;

			Bitmap bp;


			/*if ((mg.Width / Convert.ToDouble(newSize.Width)) > (mg.Height /	Convert.ToDouble(newSize.Height)))
				ratio = Convert.ToDouble(mg.Width) / Convert.ToDouble(newSize.Width);
			else
				ratio = Convert.ToDouble(mg.Height) / Convert.ToDouble(newSize.Height);
			*/

			if (mg.Width > newSize.Width)
			{
				ratio = Convert.ToDouble(newSize.Width) / Convert.ToDouble(mg.Width);
			}
			else 
			{
				ratio = Convert.ToDouble(mg.Width) / Convert.ToDouble(newSize.Width);

			}
			ratio = Convert.ToDouble(mg.Width) / Convert.ToDouble(newSize.Width);
            myThumbWidth = Math.Ceiling((double)newSize.Width);
			myThumbHeight = Math.Ceiling(mg.Height * ratio);
			

			Size thumbSize = new Size((int)myThumbWidth, (int)myThumbHeight);
			bp = new Bitmap(newSize.Width, newSize.Height);
			x = (newSize.Width - thumbSize.Width) / 2;
			y = (newSize.Height - thumbSize.Height);
			// Had to add System.Drawing class in front of Graphics ---
			System.Drawing.Graphics g = Graphics.FromImage(bp);
			g.SmoothingMode = SmoothingMode.HighQuality;
			g.InterpolationMode = InterpolationMode.HighQualityBicubic;
			g.PixelOffsetMode = PixelOffsetMode.HighQuality;
			Rectangle rect = new Rectangle(0, 0, thumbSize.Width, thumbSize.Height);
			g.DrawImage(mg, rect, 0, 0, mg.Width, mg.Height, GraphicsUnit.Pixel);

			return bp;
		}
	}



	class HChart_C1 : iChart
	{
		public MemoryStream GetReportChart()
		{
			HReportNDBProgram p = new C1();
			
			return p.GetChart();
		}
	}

	class HChart_C2 : iChart
	{
		public MemoryStream GetReportChart()
		{
			HReportNDBProgram p = new C2();
			
			return p.GetChart();
		}
	}

	class HChart_C3 : iChart
	{
		public MemoryStream GetReportChart()
		{
			HReportNDBProgram p = new C3();
			
			return p.GetChart();
		}
	}

	class HChart_C4 : iChart
	{
		public MemoryStream GetReportChart()
		{
			HReportNDBProgram p = new C4();
			
			return p.GetChart();
		}
	}

	#endregion

	
	
	#region EARS Fact Report DataSet Factory
		
	class EFReportDataSetFactory
	{
		public iDataSet GetDataSet(string fieldName)
		{
			iDataSet HDataSet = null;
			
			string ClassName = "Ndb8.Business.HDataSet_" + fieldName;

			HDataSet = (iDataSet)System.Reflection.Assembly.Load("Ndb8").CreateInstance(ClassName);
			
			return HDataSet;
		}
	}

	interface iDataSet
	{
		DataSet GetReportDataSet();
	}

	class HDataSet_Monthly : iDataSet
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
			applicationSql.Append(GetNonCalculatedElementCellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetRatioCellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT1CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT3R1C1CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT3R2C1CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT3R1C2CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT3R1C3CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT3R2C3CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT4R1C3CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT4R2C3CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetT4R3C3CellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC3R1AIANCellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC3R2BAACellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC3R3ACellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC3R4WCellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC3R5NHOPICellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC3R6IRMRCellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC4OthersCellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetApprovedFundsCellValueSql());
			applicationSql.Append(" union all ");
			applicationSql.Append(GetC2CellValueSql());
			

			applicationSql.Replace("$CURFISCALYEAR$", NdbEARSFact.currentFY);
			if(Convert.ToUInt32(NdbEARSFact.currentFY)>2009)
			{
				applicationSql.Replace("$FormCellID$","759.200812.6.1");
			}
			else
 
			{
				applicationSql.Replace("$FormCellID$","759.200708.6.1");
			}
			applicationSql.Replace("$CYMONTHSTART$", NdbEARSFact.currentFY + "09");
			applicationSql.Replace("$CYMONTHEND$", (Convert.ToInt32(NdbEARSFact.currentFY)-1).ToString() + "10");

			if (NdbEARSFact.currentLocation == "0")
			{
				applicationSql.Replace("$GROUPSTR$", "group by e.elementid");
				applicationSql.Replace("$GROUPSUMSTR$", "");
				applicationSql.Replace("$T1GROUPSUMSTR$", "");
				applicationSql.Replace("$LOCATION$", "");
				applicationSql.Replace("$LOCATIONCONDITIONSTR$", "");
				applicationSql.Replace("$T1LOCATIONCONDITIONSTR$", "");

			}
			else if (Convert.ToInt32(NdbEARSFact.currentLocation)<0)
			{
				applicationSql.Replace("$GROUPSTR$", "group by e.elementid, regionid");
				applicationSql.Replace("$GROUPSUMSTR$", "group by regionid");
				applicationSql.Replace("$T1GROUPSUMSTR$", "group by regionid");
				applicationSql.Replace("$LOCATION$", "="+ NdbEARSFact.currentLocation);
				applicationSql.Replace("$LOCATIONCONDITIONSTR$", "and regionid");
				applicationSql.Replace("$T1LOCATIONCONDITIONSTR$", "and regionid");
			}
			else 
			{
				applicationSql.Replace("$GROUPSTR$", "group by e.elementid, stateid");
				applicationSql.Replace("$GROUPSUMSTR$", "group by stateid");
				applicationSql.Replace("$LOCATION$", "="+ NdbEARSFact.currentLocation);
				applicationSql.Replace("$LOCATIONCONDITIONSTR$", "and stateid");
				applicationSql.Replace("$T1LOCATIONCONDITIONSTR$", "and a.stateid");
				applicationSql.Replace("$T1GROUPSUMSTR$", "group by a.stateid");

			}
		
			//string sqltest = applicationSql.ToString();
			return applicationSql.ToString();
		}

		#region Query 

		private string GetNonCalculatedElementCellValueSql()
		{
			return @"select e.elementid, sum(m.cellvalue) cellvalue, '' codename from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid 
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					--75007,--Direct Education Participants Receiving Supplemental Nutrition Assistance 
					--75017,--All SNAP-ED Direct Education Participants
					--75178,--Average SNAP-ED Program Delivery
					--75179,--Average Administrative Costs
					75180,--Total Average SNAP-ED Expenditures
					75540,--SNAP Recipients Actual Contacts
					75550,--Other SNAP-ED Participants Actual Contacts
					75539,--SNAP Recipients Estimated Contacts
					75549,--Other SNAP-ED Participants Estimated Contacts
					75510,--SNAP Recipients Actual Participants
					75520,--Other SNAP-ED Participants Actual Participants
					75509,--SNAP Recipients Estimated Participants
					75519,--Other SNAP-ED Participants Estimated Participants
					--75529, 75154, 75156, 75158, 75160, 75162, 75164, 75166, --(Sum) Direct & Indirect Education Estimated Total Number of People Reached
					75133, -- Total Estimated Total Number of People Reached with this element in
					75143, --75180, --Direct & Indirect Education Total Cost 75180-75143
					75510, --SNAP Participants in SNAP-ED Actual
					75520, --Other SNAP-ED Participants Actual
					75530, --Total SNAP-ED Participants Actual
					75509, --SNAP Participants in SNAP-ED Estimated
					75519, --Other SNAP-ED Participants Estimated
					75529, --Total SNAP-ED Participants Estimated

					--75574, 75573, --American Indian or Alaska Native	
					--75586, 75585, --Black or African American	
					--75580, 75579, --Asian	
					--75598, 75597, --White	
					--75592, 75591, --Native Hawaiian or Other Pacific Islander	
					--75604, 75603, 75610, 75609, 75616, 75615, 75622, 75621, 75628, 75627, --Individuals Reporting Multiple Races
					75078, --Adult Education & Job Training Sites	
					75079, --Adult Rehabilitation Centers	
					75091, --Churches	
					75081, --Community Centers	
					75082, --Elderly Service Sites	
					75083, --Emergency Food Assistance Sites	
					75084, --Extension Offices	
					75085, --Farmers' Markets	
					75086, --Food Stamp Offices	
					75087, --Food Stores	
					75094, --Head Start Programs	
					75089, --Homes	
					75090, --Libraries	
					75095, --Other Youth Education Sites	
					75092, --Public/Community Health Centers	
					75088, --Public Housing	
					75093, --Schools - students (K-12)	
					75095, --Schools - adults/parents	
					75096, --Shelters	
					75097, --WIC programs	
					75080--, --Worksites	
					--75098, 75099, 75100, 75101  --Others	
					)";
		}

		private string GetRatioCellValueSql()
		{
			return @"select T1.elementid, Case When T2.CellValue is not null and T2.CellValue <>0 then 
					T1.CellValue/T2.CellValue else null end as cellvalue, '' codename from (
					select 7500775017 as elementid, sum(m.cellvalue) cellvalue from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid  
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					75007--Direct Education Participants Receiving Supplemental Nutrition Assistance 
					)) as T1 inner join (
					select 7500775017 as elementid, sum(m.cellvalue) cellvalue from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid  
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					75017--All SNAP-ED Direct Education Participants					
					)) as T2 on T1.Elementid = T2.Elementid";
		}

		private string GetT1CellValueSql()
		{
			return @"select T1.elementid*100, Case When T2.div2 is not null and T2.div2 <>0 then 
					T1.div1/T2.div2 else null end as cellvalue, '' codename from 
					(select elementid, sum(cellvalue) as div1 from s1..tmeasure075 e 
					INNER JOIN TAgency_AgencyType AAT on e.AgencyID = AAT.AgencyID AND (
					AAT.CYMonthStart <= $CYMONTHSTART$ AND AAT.CYMonthEnd >= $CYMONTHEND$ 
					) and AAT.InventoryTypeID in ('IACESWON','IACESWN','IAINN','IAOIPWP','IAOIPWOP') 
					and e.AgencyID IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '759'  AND APFW.ProgramId = 'SNAP-ED' )  
					and FiscalYear = $CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$   
					$GROUPSTR$ having elementid in (75178,75179,75180) 
					) as T1 inner join ( 
					select count(A.agencyid) as div2 from TAgency A INNER JOIN TState S ON A.StateId = S.StateId INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHSTART$ AND AAT.CYMonthEnd >= $CYMONTHEND$) 
					and AAT.InventoryTypeID in ('IACESWON','IACESWN','IAINN','IAOIPWP','IAOIPWOP') 
					and A.AgencyID IN (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '759'  AND APFW.ProgramId = 'SNAP-ED' 
					) $T1LOCATIONCONDITIONSTR$$LOCATION$ $T1GROUPSUMSTR$	
					) as T2 on 1=1";
		}

		private string GetT3R1C1CellValueSql()
		{
			return @"select 7552975166 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75529, 75154, 75156, 75158, 75160, 75162, 75164, 75166
					) $GROUPSUMSTR$";
		}

		private string GetT3R2C1CellValueSql()
		{
			return @"select 7552975133 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75529, 75154, 75156, 75158, 75160, 75162, 75164, 75166, 75133
					) $GROUPSUMSTR$";
		}

		private string GetT3R1C2CellValueSql()
		{
			return @"select T1.elementid, Case When T1.CellValue is not null and T2.CellValue is not null then 
					T1.CellValue-T2.CellValue When T1.CellValue is not null and T2.CellValue is null then 
					T1.CellValue when T1.CellValue is null and T2.CellValue is not null then 0-T2.CellValue
					else null end as cellvalue, '' codename from (
					select 7518075143 as elementid, sum(m.cellvalue) cellvalue from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid  
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					75180
					)) as T1 inner join (
					select 7518075143 as elementid, sum(m.cellvalue) cellvalue from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid  
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					75143					
					)) as T2 on T1.Elementid = T2.Elementid";
		}

		private string GetT3R1C3CellValueSql()
		{
			return @"select T3.elementid, Case When T4.CellValue is not null and T4.CellValue <>0 then 
					T3.CellValue/T4.CellValue else 0 end as cellvalue, '' codename from (
					select 7518075166 as elementid, Case When T1.CellValue is not null and T2.CellValue is not null then 
					T1.CellValue-T2.CellValue When T1.CellValue is not null and T2.CellValue is null then 
					T1.CellValue when T1.CellValue is null and T2.CellValue is not null then 0-T2.CellValue
					else null end as cellvalue from (
					select 7518075143 as elementid, sum(m.cellvalue) cellvalue from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid  
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					75180
					)) as T1 inner join (
					select 7518075143 as elementid, sum(m.cellvalue) cellvalue from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid  
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					75143				
					)) as T2 on T1.Elementid = T2.Elementid) as T3 inner join (
					select 7518075166 as elementid, sum(cellvalue) cellvalue from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75529, 75154, 75156, 75158, 75160, 75162, 75164, 75166--, --(Sum) Direct & Indirect Education Estimated Total Number of People Reached
					) $GROUPSUMSTR$) as T4 on T3.Elementid = T4.Elementid";
		}

		private string GetT3R2C3CellValueSql()
		{
			return @"select T1.elementid, Case When T2.CellValue is not null and T2.CellValue <>0 then 
					T1.CellValue/T2.CellValue else 0 end as cellvalue, '' codename from (
					select 7518075133 as elementid, sum(m.cellvalue) cellvalue from telement e left outer join s1..tmeasure075 m on e.elementid = m.elementid  
					and fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ $GROUPSTR$ having e.elementid in (
					75180
					)) as T1 inner join (
					select 7518075133 as elementid, sum(cellvalue) cellvalue from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75529, 75154, 75156, 75158, 75160, 75162, 75164, 75166, 75133
					) $GROUPSUMSTR$) as T2 on T1.Elementid = T2.Elementid";
		}

		private string GetT4R1C3CellValueSql()
		{
			return @"select 7551075509 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75510, 75509
					) $GROUPSUMSTR$";
		}

		private string GetT4R2C3CellValueSql()
		{
			return @"select 7552075519 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75520, 75519
					) $GROUPSUMSTR$";
		}

		private string GetT4R3C3CellValueSql()
		{
			return @"select 7553075529 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75530, 75529
					) $GROUPSUMSTR$";
		}

		private string GetC3R1AIANCellValueSql()
		{
			return @"select 7557375574 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75573, 75574
					) $GROUPSUMSTR$";
		}

		private string GetC3R2BAACellValueSql()
		{
			return @"select 7558575586 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75585, 75586
					) $GROUPSUMSTR$";
		}

		private string GetC3R3ACellValueSql()
		{
			return @"select 7557975580 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75579, 75580
					) $GROUPSUMSTR$";
		}

		private string GetC3R4WCellValueSql()
		{
			return @"select 7559775598 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75597, 75598
					) $GROUPSUMSTR$";
		}

		private string GetC3R5NHOPICellValueSql()
		{
			return @"select 7559175592 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75591, 75592
					) $GROUPSUMSTR$";
		}

		private string GetC3R6IRMRCellValueSql()
		{
			return @"select 7560475627 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75604, 75603, 75610, 75609, 75616, 75615, 75622, 75621, 75628, 75627
					) $GROUPSUMSTR$";
		}

		private string GetC4OthersCellValueSql()
		{
			return @"select 7509875101 as elementid, sum(cellvalue) cellvalue, '' codename from s1..tmeasure075  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75098, 75099, 75100, 75101
					) $GROUPSUMSTR$";
		}


		private string GetApprovedFundsCellValueSql()
		{
			return @"select 75200 as elementid, sum(cellvalue) cellvalue, '' codename from P1..TPermanentData  
					where fiscalyear=$CURFISCALYEAR$ $LOCATIONCONDITIONSTR$$LOCATION$ and elementid in (
					75200
					) $GROUPSUMSTR$";
		}

		private string GetC2CellValueSql()
		{
			
			/*return @"select 6 as elementid, Count(C.CodeId) as CellValue, 
					Replace(Lower(Substring(CodeName, 4, Len(CodeName)-3)), 
'fat free & low fat milk or equiv (& alternate calcium sources)','fat free & low milk or equiv') As CodeName 
					FROM (SELECT Distinct regionid, stateid, ForCYMonth, 
					SubmissionId FROM FGetRecentSubmission('759',$CURFISCALYEAR$09,$CURFISCALYEAR$09)) S
					INNER JOIN TSubmissionDataText759 SD ON S.SubmissionId = SD.SubmissionId
					INNER JOIN TProgram_Form_Code C ON CHARINDEX(C.CodeId , SD.CellValue) > 0 
					WHERE SD.FormCellID = '759.200708.6.1' AND CodeGroupId = '6' 
					and forcymonth = $CURFISCALYEAR$09 $LOCATIONCONDITIONSTR$$LOCATION$
					GROUP BY C.CodeId, Replace(Lower(Substring(CodeName, 4, Len(CodeName)-3)), 
'fat free & low fat milk or equiv (& alternate calcium sources)','fat free & low milk or equiv') order by codename";*/
		
		// The following code replaced the above due to the 260 tables and views limits while calling Backend functions

			return @"select 6 as elementid, Count(C.CodeId) as CellValue, 
					REPLACE(Replace(Lower(Substring(CodeName, 4, Len(CodeName)-3)), 
					'fat free & low fat milk or equiv (& alternate calcium sources)','fat free & low milk or equiv'), 'mypyramid', 'myplate') As CodeName 
					FROM (SELECT Distinct regionid, stateid, ForCYMonth, 
					SubmissionId FROM  (     
						SELECT TS.*, TSD.FORMCELLID, TSD.CELLVALUE,LC.LetterofCreditNumber, AG.NAME AS AGENCYNAME, ST.NAME AS STATENAME, ST.STATEID, ST.REGIONID
						FROM 
						(
						SELECT T1.SUBMISSIONID, T1.FORMID, T1.AGENCYID,T1.PROGRAMID, T1.FORCYMONTH, T1.ONCYMONTH, T1.VERSION, T1.SUBMISSIONTYPEID,  T1.REVISION
						FROM DBO.FSUBMISSIONRECENTTYPE('759') T1
						INNER JOIN 
							(
							SELECT AGENCYID, PROGRAMID,FORCYMONTH, ONCYMONTH, VERSION, SUBMISSIONTYPEID,  MAX (REVISION) MAXREVISION
							FROM 		
									(	SELECT   AGENCYID, PROGRAMID,VERSION,SUBMISSIONTYPEID, FORCYMONTH ,  REVISION, MAX (ONCYMONTH ) ONCYMONTH
										FROM 								
										
										(SELECT S1.* FROM
											(
											SELECT TSubmission759.*, TSubmissionType.SubmissionTypeWeight
											FROM dbo.TSubmission759
											INNER JOIN dbo.TSubmissionType ON TSubmission759.SubmissionTypeId = TSubmissionType.SubmissionTypeId
											WHERE FormId = '759' AND StatusId = 'P'
											) S1
											INNER JOIN
											(
											SELECT AgencyId, FormId, Version, ProgramId, ForCYMonth, OnCYMonth, MAX((SubmissionTypeWeight * 100) + Revision) SubmissionTypeRevision
											FROM dbo.TSubmission759
											INNER JOIN dbo.TSubmissionType ON TSubmission759.SubmissionTypeId = TSubmissionType.SubmissionTypeId
											WHERE FormId = '759' AND StatusId = 'P'
											GROUP BY AgencyId, FormId, Version, ProgramId, ForCYMonth, OnCYMonth
											) S2
											ON S1.AgencyId = S2.AgencyId AND S1.FormId = S2.FormId AND S1.ProgramId = S2.ProgramId AND S1.ForCYMonth = S2.ForCYMonth AND S1.OnCYMonth = S2.OnCYMonth AND S1.SubmissionTypeWeight = (S2.SubmissionTypeRevision / 100) AND S1.Revision = (S2.SubmissionTypeRevision % 100)
											) as [FSubmissionRecentType]								
									WHERE FORCYMONTH BETWEEN $CURFISCALYEAR$09 AND $CURFISCALYEAR$09
									GROUP BY  AGENCYID, PROGRAMID,VERSION,SUBMISSIONTYPEID, FORCYMONTH,REVISION 
								)  AS T1
						GROUP BY AGENCYID, PROGRAMID,FORCYMONTH, ONCYMONTH, VERSION, SUBMISSIONTYPEID, ONCYMONTH 
						) AS T2 ON 
					T1.AGENCYID =T2.AGENCYID AND T1.FORCYMONTH=T2.FORCYMONTH 
					AND T1.VERSION=T2.VERSION AND T1.ONCYMONTH=T2.ONCYMONTH 
					AND T1.SUBMISSIONTYPEID =T2.SUBMISSIONTYPEID AND T1.REVISION=T2.MAXREVISION
								UNION ALL
					SELECT SUBMISSIONID, FORMID, AGENCYID,PROGRAMID, FORCYMONTH, ONCYMONTH, VERSION, SUBMISSIONTYPEID,  REVISION
					FROM TSUBMISSIONESTIMATE 
					WHERE 
					FORMID ='759' AND 
					FORCYMONTH BETWEEN $CURFISCALYEAR$09 AND $CURFISCALYEAR$09
					) AS TS
					INNER  JOIN TAGENCY AG ON AG.AGENCYID =TS.AGENCYID
					INNER  JOIN TSTATE ST ON ST.STATEID =AG.STATEID
					INNER JOIN TSUBMISSIONDATA TSD ON TSD.SUBMISSIONID = TS.SUBMISSIONID AND TSD.FORMID = TS.FORMID 
					LEFT JOIN TLETTEROFCREDIT LC ON LC.AGENCYID =TS.AGENCYID AND LC.PROGRAMID =TS.PROGRAMID AND TS.FORCYMONTH BETWEEN LC.CYMONTHSTART AND LC.CYMONTHEND 
					) as FGetRecentSubmission) S
					INNER JOIN TSubmissionDataText759 SD ON S.SubmissionId = SD.SubmissionId
					INNER JOIN TProgram_Form_Code C ON CHARINDEX(C.CodeId , SD.CellValue) > 0 
					WHERE SD.FormCellID = '$FormCellID$' AND CodeGroupId = '6' 
					and forcymonth = $CURFISCALYEAR$09 $LOCATIONCONDITIONSTR$$LOCATION$
					GROUP BY C.CodeId, Replace(Lower(Substring(CodeName, 4, Len(CodeName)-3)), 
					'fat free & low fat milk or equiv (& alternate calcium sources)','fat free & low milk or equiv') order by codename";		
		
		}
		
		#endregion
	}
	
	#endregion

	#region NDB Programs
	
	#region Common fields

	class TotalApprovedFunds : HReportNDBProgram
	{
		// Constructor 
		public TotalApprovedFunds() 
		{  
			base.ElementID = "75200";
			base.Currency =true;
			base.FigureUnit = "";
		}
	}

	class Ratio : HReportNDBProgram
	{
		// Constructor 
		public Ratio() 
		{  
			base.ElementID = "7500775017";
			base.Currency =false;
			base.FigureUnit = "Ptg";
		}
	}

	#region table 1
	class T1R1C1 : HReportNDBProgram
	{
		// Constructor 
		public T1R1C1() 
		{  
			base.ElementID = "7517800";
			base.Currency =true;
			base.FigureUnit = "";
		}
	}

	class T1R2C1 : HReportNDBProgram
	{
		// Constructor 
		public T1R2C1() 
		{  
			base.ElementID = "7517900";
			base.Currency =true;
			base.FigureUnit = "";
		}
	}

	class T1R3C1 : HReportNDBProgram
	{
		// Constructor 
		public T1R3C1() 
		{  
			base.ElementID = "7518000";
			base.Currency =true;
			base.FigureUnit = "";
		}
	}
	#endregion

	#region table 2

	class T2R1C1 : HReportNDBProgram
	{
		// Constructor 
		public T2R1C1() 
		{  
			base.ElementID = "75540";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T2R1C2 : HReportNDBProgram
	{
		// Constructor 
		public T2R1C2() 
		{  
			base.ElementID = "75539";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T2R1C3 : HReportNDBProgram
	{
		// Constructor 
		public T2R1C3() 
		{  
			base.ElementID = "75510";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T2R1C4 : HReportNDBProgram
	{
		// Constructor 
		public T2R1C4() 
		{  
			base.ElementID = "75509";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T2R2C1 : HReportNDBProgram
	{
		// Constructor 
		public T2R2C1() 
		{  
			base.ElementID = "75550";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T2R2C2 : HReportNDBProgram
	{
		// Constructor 
		public T2R2C2() 
		{  
			base.ElementID = "75549";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T2R2C3 : HReportNDBProgram
	{
		// Constructor 
		public T2R2C3() 
		{  
			base.ElementID = "75520";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T2R2C4 : HReportNDBProgram
	{
		// Constructor 
		public T2R2C4() 
		{  
			base.ElementID = "75519";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	#endregion

	#region table 3

	class T3R1C1 : HReportNDBProgram
	{
		// Constructor 
		public T3R1C1() 
		{  
			base.ElementID = "7552975166";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T3R1C2 : HReportNDBProgram
	{
		// Constructor 
		public T3R1C2() 
		{  
			base.ElementID = "7518075143";
			base.Currency =true;
			base.FigureUnit = "";
		}
	}

	class T3R1C3 : HReportNDBProgram
	{
		// Constructor 
		public T3R1C3() 
		{  
			base.ElementID = "7518075166";
			base.Currency =true;
			base.FigureUnit = "D2";
		}
	}	

	class T3R2C1 : HReportNDBProgram
	{
		// Constructor 
		public T3R2C1() 
		{  
			base.ElementID = "7552975133";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T3R2C2 : HReportNDBProgram
	{
		// Constructor 
		public T3R2C2() 
		{  
			base.ElementID = "75180";
			base.Currency =true;
			base.FigureUnit = "";
		}
	}

	class T3R2C3 : HReportNDBProgram
	{
		// Constructor 
		public T3R2C3() 
		{  
			base.ElementID = "7518075133";
			base.Currency =true;
			base.FigureUnit = "D2";
		}
	}
	#endregion

	#region table 4

	class T4R1C1 : HReportNDBProgram
	{
		// Constructor 
		public T4R1C1() 
		{  
			base.ElementID = "75510";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T4R1C2 : HReportNDBProgram
	{
		// Constructor 
		public T4R1C2() 
		{  
			base.ElementID = "75509";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T4R1C3 : HReportNDBProgram
	{
		// Constructor 
		public T4R1C3() 
		{  
			base.ElementID = "7551075509";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}	

	class T4R2C1 : HReportNDBProgram
	{
		// Constructor 
		public T4R2C1() 
		{  
			base.ElementID = "75520";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T4R2C2 : HReportNDBProgram
	{
		// Constructor 
		public T4R2C2() 
		{  
			base.ElementID = "75519";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T4R2C3 : HReportNDBProgram
	{
		// Constructor 
		public T4R2C3() 
		{  
			base.ElementID = "7552075519";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T4R3C1 : HReportNDBProgram
	{
		// Constructor 
		public T4R3C1() 
		{  
			base.ElementID = "75530";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T4R3C2 : HReportNDBProgram
	{
		// Constructor 
		public T4R3C2() 
		{  
			base.ElementID = "75529";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}

	class T4R3C3 : HReportNDBProgram
	{
		// Constructor 
		public T4R3C3() 
		{  
			base.ElementID = "7553075529";
			base.Currency =false;
			base.FigureUnit = "";
		}
	}
	#endregion	


	#endregion

	#region Chart fields

	class C1: HReportNDBProgram
	{
		// Constructor 
		public C1()
		{			
			base.ElementID = "75510, 75509, 75520, 75519";			
			base.ChartTitle = "SNAP-ED Participants by SNAP Status"; 
			base.RptChartType = ChartType.Pie;
			base.CLegend = true;
			base.LegendFontSize = 5;
			base.CTitleSize = 7;			
			base.PColor = Color.White;
			base.LowerRightRow = 19;
			base.LowerRightColumn = 7;
			base.PlotAreaHeight = 1800;
			base.PlotAreaWidth = 1800;
			base.PlotAreaY = 1500;
			base.RptLabelPositionType = LabelPositionType.OutsideEnd;
			base.DatalabelsIsValueShown = false;
			base.DatalabelsIsPercentageShown = true;
			base.DatalabelsIsCategoryNameShown = true;
			base.DataLabelsTextSize = 5;
			base.WhichDT = "";
		}
		
/*
		override public MemoryStream GetChart()
		{
			DataTable dt = GetProcessedDT();
			int DTRowCount = dt.Rows.Count;
			
			//Instantiating a Workbook object
			Workbook workbook = new Workbook(); 

			//Adding a new worksheet to the Workbook object
			workbook.Worksheets.Add(); 

			//Obtaining the reference of the newly added worksheet by passing its sheet index
			Worksheet worksheet = workbook.Worksheets[0];

			//worksheet.Cells.ImportDataTable(dt,true,"A1");
			dt.DefaultView.Sort = "Title";
			//worksheet.Cells.ImportDataTable(dt.DefaultView.Table,true,"A1");
			worksheet.Cells.ImportDataView(dt.DefaultView, false, 1, 0, false);

			//workbook.Worksheets[0].AutoFitColumn(1);
 
			workbook.Worksheets[0].Charts.Add(base.RptChartType, 0, 0,20,9);
						
			Chart Ch = workbook.Worksheets[0].Charts[0];

			Ch.NSeries.Add("B2:B" + (DTRowCount+1).ToString(), true);
			Ch.NSeries.CategoryData = "A2:A" + (DTRowCount+1).ToString();
			
			//Set the DataLabels in the chart
			DataLabels datalabels;

			for (int i = 0; i < Ch.NSeries.Count; i++)
			{
				datalabels = Ch.NSeries[i].DataLabels;
				datalabels.Postion = LabelPositionType.OutsideEnd;
				datalabels.IsCategoryNameShown = true;
				datalabels.IsValueShown = false;
				datalabels.IsPercentageShown = true;
				datalabels.IsLegendKeyShown = false; 
				datalabels.TextFont.Size = 8;
				datalabels.IsBubbleSizeShown = true;
			}
                     
			Ch.IsLegendShown = base.CLegend;
			Ch.Legend.TextFont.Size = 9;
			

			Ch.Title.Text = base.ChartTitle;
			Ch.Title.TextFont.IsBold = true;
			Ch.Title.TextFont.Size = base.CTitleSize;
			Ch.Title.Border.IsVisible = false;

			Ch.PlotArea.Area.ForegroundColor = base.PColor;
			//Ch.PlotArea.Area.BackgroundColor = Color.White;
			Ch.PlotArea.Border.IsVisible = false;
			Ch.ChartArea.Border.IsVisible = true;
			Ch.PlotArea.Height = 2000;
			Ch.PlotArea.Width = 2000;
			Ch.PlotArea.Y = 1500;
			
			//Ch.Walls.ForegroundColor = Color.LightGray;

			MemoryStream ms = new MemoryStream();
			Ch.ToImage(ms, ImageFormat.Emf);			
			return ms;
			
		}*/

	}

	class C2: HReportNDBProgram
	{
		// Constructor 
		public C2()
		{			
			base.ElementID = "6";				
			base.ChartTitle = "Primary Content of Direct Education" + Environment.NewLine + "(% of agencies addressing)"; 
			base.RptChartType = ChartType.Pie;		
			base.CLegend = true;
			base.LegendFontSize = 5;
			base.CTitleSize = 7;			
			base.PColor = Color.White;
			base.LowerRightRow = 19;
			base.LowerRightColumn = 7;
			base.PlotAreaHeight = 1800;
			base.PlotAreaWidth = 1800;
			base.PlotAreaY = 1500;
			base.RptLabelPositionType = LabelPositionType.OutsideEnd;
			base.DatalabelsIsValueShown = false;
			base.DatalabelsIsPercentageShown = true;
			base.DatalabelsIsCategoryNameShown = false;
			base.DataLabelsTextSize = 5;
			base.WhichDT = "Special";
			
		}		
/*
		override public MemoryStream GetChart()
		{					
			DataTable dt = GetProcessedDTC2();
			int DTRowCount = dt.Rows.Count;
			
			//Instantiating a Workbook object
			Workbook workbook = new Workbook(); 

			//Adding a new worksheet to the Workbook object
			workbook.Worksheets.Add(); 

			//Obtaining the reference of the newly added worksheet by passing its sheet index
			Worksheet worksheet = workbook.Worksheets[0];

			//worksheet.Cells.ImportDataTable(dt,true,"A1");
			dt.DefaultView.Sort = "Title";
			//worksheet.Cells.ImportDataTable(dt.DefaultView.Table,true,"A1");
			worksheet.Cells.ImportDataView(dt.DefaultView, false, 1, 0, false);

			//workbook.Worksheets[0].AutoFitColumn(1);
 
			workbook.Worksheets[0].Charts.Add(base.RptChartType, 0, 0,20,9);
						
			Chart Ch = workbook.Worksheets[0].Charts[0];

			Ch.NSeries.Add("B2:B" + (DTRowCount+1).ToString(), true);
			Ch.NSeries.CategoryData = "A2:A" + (DTRowCount+1).ToString();
			
			//Set the DataLabels in the chart

			DataLabels datalabels;

			for (int i = 0; i < Ch.NSeries.Count; i++)
			{
				datalabels = Ch.NSeries[i].DataLabels;
				datalabels.Postion = LabelPositionType.OutsideEnd;
				datalabels.IsCategoryNameShown = false;
				datalabels.IsValueShown = false;
				datalabels.IsPercentageShown = true;
				datalabels.IsLegendKeyShown = false; 
				datalabels.TextFont.Size = 8;
				//datalabels.IsBubbleSizeShown = true;
			}

                     
			Ch.IsLegendShown = base.CLegend;
			Ch.Legend.TextFont.Size = 9;
			

			Ch.Title.Text = base.ChartTitle;
			Ch.Title.TextFont.IsBold = true;
			Ch.Title.TextFont.Size = base.CTitleSize;
			Ch.Title.Border.IsVisible = false;

			Ch.PlotArea.Area.ForegroundColor = base.PColor;
			//Ch.PlotArea.Area.BackgroundColor = Color.White;
			Ch.PlotArea.Border.IsVisible = false;
			Ch.ChartArea.Border.IsVisible = true;
			Ch.PlotArea.Height = 2000;
			Ch.PlotArea.Width = 2000;
			Ch.PlotArea.Y = 1500;
			
			//Ch.Walls.ForegroundColor = Color.LightGray;

			MemoryStream ms = new MemoryStream();
			Ch.ToImage(ms, ImageFormat.Emf);			
			return ms;			
		}*/


	}
    
	class C3: HReportNDBProgram
	{
		// Constructor 
		public C3()
		{					
			base.ElementID = "7557375574, 7558575586, 7557975580, 7559775598, 7559175592, 7560475627";
			base.ChartTitle = "SNAP-ED Participants by Race"; 
			base.RptChartType = ChartType.DoughnutExploded;			
			base.CLegend = true;
			base.LegendFontSize = 5;
			base.CTitleSize = 7;			
			base.PColor = Color.White;
			base.LowerRightRow = 21;
			base.LowerRightColumn = 7;
			base.PlotAreaHeight = 1800;
			base.PlotAreaWidth = 1800;
			base.PlotAreaY = 1500;
			base.RptLabelPositionType = LabelPositionType.InsideEnd;
			base.DatalabelsIsValueShown = false;
			base.DatalabelsIsPercentageShown = true;
			base.DatalabelsIsCategoryNameShown = false;
			base.DataLabelsTextSize = 5;
			base.WhichDT = "";
		}
		
		/*
		override public MemoryStream GetChart()
		{			
			DataTable dt = GetProcessedDT();
			int DTRowCount = dt.Rows.Count;
			
			//Instantiating a Workbook object
			Workbook workbook = new Workbook(); 

			//Adding a new worksheet to the Workbook object
			workbook.Worksheets.Add(); 

			//Obtaining the reference of the newly added worksheet by passing its sheet index
			Worksheet worksheet = workbook.Worksheets[0];

			worksheet.Cells.ImportDataTable(dt,true,"A1");

			//workbook.Worksheets[0].AutoFitColumn(1);
 
			//int ChartIndex = workbook.Worksheets[0].Charts.Add(ChartType.Column3DClustered, 0, 0,21,10);
			//workbook.Worksheets[0].Charts.Add(base.RptChartType, 0, 0,15,7);
			workbook.Worksheets[0].Charts.Add(base.RptChartType, 0, 0,22,9);
						
			Chart Ch = workbook.Worksheets[0].Charts[0];

			Ch.NSeries.Add("B2:B" + (DTRowCount+1).ToString(), true);
			Ch.NSeries.CategoryData = "A2:A" + (DTRowCount+1).ToString();
			
			//Set the DataLabels in the chart

			DataLabels datalabels;

			for (int i = 0; i < Ch.NSeries.Count; i++)
			{
				datalabels = Ch.NSeries[i].DataLabels;
				datalabels.Postion = LabelPositionType.InsideEnd;
				datalabels.IsCategoryNameShown = false;
				datalabels.IsValueShown = false;
				datalabels.IsPercentageShown = true;
				datalabels.IsLegendKeyShown = false;
				datalabels.TextFont.Size = 8;
			}
                   
			Ch.IsLegendShown = base.CLegend;
			
			Ch.Legend.TextFont.Size = 7;
			Ch.Legend.Height =100;
			Ch.Legend.Width = 160;
			Ch.Legend.AutoScaleFont = true;
			

			Ch.Title.Text = base.ChartTitle;
			Ch.Title.TextFont.IsBold = true;
			Ch.Title.TextFont.Size = base.CTitleSize;
			Ch.Title.Border.IsVisible = false;

			Ch.PlotArea.Area.ForegroundColor = base.PColor;
			//Ch.PlotArea.Area.BackgroundColor = Color.White;
			Ch.PlotArea.Border.IsVisible = false;
			Ch.ChartArea.Border.IsVisible = true;
			
			//Ch.Walls.ForegroundColor = Color.LightGray;

			MemoryStream ms = new MemoryStream();
			Ch.ToImage(ms, ImageFormat.Emf);			
			return ms;			
		}*/
	}
    
		
	class C4: HReportNDBProgram
	{			
		// Constructor 
		public C4()
		{		
			base.FigureUnit = "";	
			base.ElementID = "75078,75079,75091,75081,75082,75083,75084,75085,75086,75087,75094,75089,75090,75095,75092,75088,75093,75095,75096,75097,75080,7509875101";

			base.ChartXAxisWording = "Q";			
			base.ChartTitle = "SNAP-ED Delivery Site"; 
			base.RptChartType = ChartType.Bar;
			base.YTitle = "Number of Different Sites";
			base.XTitle = "Location";
			base.CLegend = false;
			base.LegendFontSize = 3;
			base.LowerRightRow = 30;
			base.LowerRightColumn = 7;
			base.CTitleSize = 5;
			base.XTitleSize = 4;
			base.YTitleSize = 4;
			base.YTickLable = 3;
			base.PColor = Color.White;
			base.SortString = "Title";
			base.DataLabelsTextSize = 3;
			base.WhichDT = "";
			
		}
		
		/*
		override public MemoryStream GetChart()
		{			
			DataTable dt = GetProcessedDT();
			int DTRowCount = dt.Rows.Count;
			
			//Instantiating a Workbook object
			Workbook workbook = new Workbook(); 

			//Adding a new worksheet to the Workbook object
			workbook.Worksheets.Add(); 

			//Obtaining the reference of the newly added worksheet by passing its sheet index
			Worksheet worksheet = workbook.Worksheets[0];
			dt.DefaultView.Sort = "Title";
			//worksheet.Cells.ImportDataTable(dt.DefaultView.Table,true,"A1");
			worksheet.Cells.ImportDataView(dt.DefaultView, false, 1, 0, false);

			//workbook.Worksheets[0].AutoFitColumn(1);
 
			//int ChartIndex = workbook.Worksheets[0].Charts.Add(ChartType.Column3DClustered, 0, 0,21,10);
			//workbook.Worksheets[0].Charts.Add(base.RptChartType, 0, 0,15,7);
			workbook.Worksheets[0].Charts.Add(base.RptChartType, 0, 0,30,9);
						
			Chart Ch = workbook.Worksheets[0].Charts[0];

			Ch.NSeries.Add("B2:B" + (DTRowCount+1).ToString(), true);
			Ch.NSeries.CategoryData = "A2:A" + (DTRowCount+1).ToString();
			Ch.NSeries[0].DataLabels.IsValueShown = true;
			Ch.NSeries[0].DataLabels.TextFont.Size = 6;


			for (int i = 0; i < Ch.NSeries[0].Points.Count; i++)
			{
				Ch.NSeries[0].Points[i].Border.IsVisible = false;
				Ch.NSeries[0].Points[i].Area.ForegroundColor = System.Drawing.Color.SteelBlue;
			}
			      
			Ch.ValueAxis.TickLabels.Number = base.YTickLable;
			Ch.ValueAxis.TickLabels.Font.Size = 7;
			Ch.ValueAxis.MajorGridLines.IsVisible = false;
								
			
			Ch.CategoryAxis.TickLabels.Font.Size = 7;
			Ch.CategoryAxis.IsPlotOrderReversed = true;
			
				

			Title valTitle = Ch.ValueAxis.Title;
			valTitle.Text = base.YTitle;
			valTitle.TextFont.Size = base.YTitleSize;
			valTitle.TextFont.IsBold = true;		
			valTitle.Border.IsVisible = false;
			valTitle.TextDirection = TextDirectionType.LeftToRight;
			valTitle.Rotation = 0;
			
            
            
			Title catTitle = Ch.CategoryAxis.Title;  
			catTitle.Text = base.XTitle;
			catTitle.TextFont.Size = base.XTitleSize;
			catTitle.TextFont.IsBold = true;
			catTitle.Border.IsVisible = false;
			catTitle.Rotation = 90;
			
           
			Ch.IsLegendShown = base.CLegend;
			
			//Ch.Legend.TextFont.Size = 6;

			Ch.Title.Text = base.ChartTitle;
			Ch.Title.TextFont.IsBold = true;
			Ch.Title.TextFont.Size = base.CTitleSize;
			Ch.Title.Border.IsVisible = false;

			Ch.PlotArea.Area.ForegroundColor = base.PColor;
			//Ch.PlotArea.Area.BackgroundColor = Color.White;
			Ch.PlotArea.Border.IsVisible = false;
			Ch.ChartArea.Border.IsVisible = true;
			
			//Ch.Walls.ForegroundColor = Color.LightGray;

			MemoryStream ms = new MemoryStream();
			Ch.ToImage(ms, ImageFormat.Emf);			
			return ms;			
		}*/
	}		
	#endregion	

	#endregion

	#region Report Visitor
		
	public struct HReportDataViewSet
	{
		public decimal CellValue;
		public bool nullData;		
	}
	// "Visitor" 

	interface IVisitor
	{
		void Visit(Element element);
			
		string GetFigure();
		string GetTableFigure();

	}

	// "ConcreteVisitor1" 

//	class WordVisitor : IVisitor
//	{
//		protected string processedFigure, processedTableFigure, x;
//
//		protected decimal numberField, ptgField;
//		
//		public void Visit(Element element)
//		{
//				
//		}
//				
//		public string GetFigure()
//		{
//			return processedFigure;
//		}
//		public string GetTableFigure()
//		{
//			return processedTableFigure;
//		}
//
//	}

	// "Element" 


	abstract class Element
	{
		public abstract void Accept(IVisitor visitor);
	}


	

	// "ConcreteElement" 

	class HReportNDBProgram : Element
	{
		
		//private string connectionString = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"];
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
		public HReportNDBProgram()
		{
			
		}

		public string GetElementList()
		{
			elementList += elementID + ","; 
			return elementList;
		}		

		#region Data Processing functions
		public string GetFigure()
		{
			string processedFigure = "";

			if (!GetWord().nullData)
			{
				if (currency)
				{
					if (figureUnit.ToUpper() == "D2")
					{
						processedFigure = String.Format("${0:#,0.00}", GetWord().CellValue);
					}
					else if (figureUnit.ToUpper() == "PTG") 
					{
						processedFigure = String.Format("{0:#,0.00}%", GetWord().CellValue*100);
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
						processedFigure = String.Format("{0:0,0.00}", GetWord().CellValue);
					}
					else if (figureUnit.ToUpper() == "PTG") 
					{
						processedFigure = String.Format("{0:0,0.00}%", GetWord().CellValue*100);
					}
					else 
					{
						processedFigure = String.Format("{0:0,0}", GetWord().CellValue);	
					}					
				}
			}
			else 
			{
				processedFigure = "";
			}
			return processedFigure;
		}

		public HReportDataViewSet GetWord()
		{
			HReportDataViewSet HRDVS = new HReportDataViewSet();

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
			DataTable dt = NdbEARSFact.EFactReportDS.Tables[0];
			DataView dv = dt.DefaultView;
			dv.RowFilter = "ElementID in (" + elementID + ")";
			dv.Sort = sortString;
			return dv;				
		}

		private DataView GetChartDV()
		{
			DataTable dt = NdbEARSFact.EFactReportDS.Tables[0];
			/*DataTable dt1 = new DataTable("FirstTable");
			dt1.Columns.Add("ElementId", Type.GetType("System.String"));
			dt1.Columns.Add("CellValue", Type.GetType("System.Int64"));			
			foreach(DataRowView drv in dt.DefaultView)
			{
				DataRow r = dt1.NewRow();

				r["ElementId"]= drv["ElementId"];	
					
				if (drv["CellValue"]!=DBNull.Value)
				{		
					r["CellValue"]= Convert.ToInt64(drv["CellValue"]);
				}
				else 
				{
					r["CellValue"] = 0;

				}
				dt1.Rows.Add(r);
			}

			DataTable dt2 = NdbEARSFact.mappingDT;
			DataTable MappedDT = LeftJoinDataTable(dt2, dt1,"ElementID","ElementID");
			*/			
			DataView dv = dt.DefaultView;
					
			dv.RowFilter = "ElementID in (" + elementID + ")";

			//dv.Sort = sortString;

			return dv;				
		}

		protected DataTable GetProcessedDT()
		{
			DataTable newDT  = new DataTable("ChartTable");
			newDT.Columns.Add("Title", Type.GetType("System.String"));
			newDT.Columns.Add("CellValue", Type.GetType("System.Int64"));

			DataTable dt1 = new DataTable("FirstTable");
			dt1.Columns.Add("ElementID", Type.GetType("System.String"));
			dt1.Columns.Add("CellValue", Type.GetType("System.Int64"));
			if (GetChartDV().Count>0)
			{
				foreach(DataRowView drv in GetChartDV())
				{
					DataRow r = dt1.NewRow();

					r["ElementID"]= drv["ElementID"];	
					
					if (drv["CellValue"]!=DBNull.Value)
					{		
						r["CellValue"]= Convert.ToInt64(drv["CellValue"]);
					}
					else 
					{
						r["CellValue"] = 0;

					}
					dt1.Rows.Add(r);
				}
			
				DataTable dt2 = NdbEARSFact.mappingDT;
				DataTable MappedDT = InnerJoinDataTable(dt2, dt1,"ElementID","ElementID");				
				
				foreach(DataRow dr in MappedDT.Rows)
				{
					DataRow r = newDT.NewRow();

					r["Title"]= dr["Title"];	
					
					if (dr["CellValue"]!=DBNull.Value)
					{		
						r["CellValue"]= Convert.ToInt64(dr["CellValue"]);
					}
					else 
					{
						r["CellValue"] = 0;
					}
					newDT.Rows.Add(r);
				}
			}
			else 
			{
				DataRow r = newDT.NewRow();
				r["Title"]= "No Data!";
				newDT.Rows.Add(r);
			}
			
			return newDT;
		}


		protected DataTable GetProcessedDT2()
		{
			DataTable newDT  = new DataTable("ChartTable");
			newDT.Columns.Add("Title", Type.GetType("System.String"));
			newDT.Columns.Add("CellValue", Type.GetType("System.Int64"));
			if (GetChartDV().Count>0)
			{
				foreach(DataRowView drv in GetChartDV())
				{
					DataRow r = newDT.NewRow();

					r["Title"]= drv["CodeName"];	
					
					if (drv["CellValue"]!=DBNull.Value)
					{		
						r["CellValue"]= Convert.ToInt64(drv["CellValue"]);
					}
					else 
					{
						r["CellValue"] = 0;
					}
					newDT.Rows.Add(r);
				}
			}
			else 
			{
				DataRow r = newDT.NewRow();
				r["Title"]= "No Data!";
				newDT.Rows.Add(r);
			}
	
			return newDT;
		}

		#endregion

		#region Chart Processing functions
		
		public virtual MemoryStream GetChart()
		{
			
			DataTable dt = new DataTable();
			if (whichDT.ToUpper() == "SPECIAL")
			{
				dt = GetProcessedDT2();
			}
			else 
			{
				dt = GetProcessedDT();
			}
			
			int DTRowCount = dt.Rows.Count;
			
			//Instantiating a Workbook object
			Workbook workbook = new Workbook(); 

			//Adding a new worksheet to the Workbook object
			workbook.Worksheets.Add(); 

			//Obtaining the reference of the newly added worksheet by passing its sheet index
			Worksheet worksheet = workbook.Worksheets[0];

			//worksheet.Cells.ImportDataTable(dt,true,"A1");
			worksheet.Cells.ImportDataView(dt.DefaultView, false, 1, 0, false);
			//workbook.Worksheets[0].AutoFitColumn(1);
 
			//int ChartIndex = workbook.Worksheets[0].Charts.Add(ChartType.Column3DClustered, 0, 0,21,10);
			workbook.Worksheets[0].Charts.Add(rptChartType, 0, 0,lowerRightRow,lowerRightColumn);
						
			Chart Ch = workbook.Worksheets[0].Charts[0];

			Ch.NSeries.Add("B2:B" + (DTRowCount+1).ToString(), true);
			Ch.NSeries.CategoryData = "A2:A" + (DTRowCount+1).ToString();
			
            
			/*Ch.ValueAxis.TickLabels.Number = yTickLable;
			Ch.ValueAxis.TickLabels.Font.Size = 7;
			Ch.CategoryAxis.TickLabels.Font.Size = 7;
				

			Title valTitle = Ch.ValueAxis.Title;
			valTitle.Text = yTitle;
			valTitle.TextFont.Size = yTitleSize;
			valTitle.TextFont.IsBold = true;		
			valTitle.Border.IsVisible = false;            
            
			Title catTitle = Ch.CategoryAxis.Title;  
			catTitle.Text = xTitle;
			catTitle.TextFont.Size = xTitleSize;
			catTitle.TextFont.IsBold = true;
			catTitle.Border.IsVisible = false;
            */
           
			Ch.IsLegendShown = cLegend;
			Ch.Legend.TextFont.Size = legendFontSize;

		 	Ch.Title.Text = chartTitle;
			Ch.Title.TextFont.IsBold = true;
			Ch.Title.TextFont.Size = cTitleSize;
			Ch.Title.Border.IsVisible = false;

			Ch.PlotArea.Area.ForegroundColor = pColor;
			//Ch.PlotArea.Area.BackgroundColor = Color.White;
			Ch.PlotArea.Border.IsVisible = false;
			Ch.ChartArea.Border.IsVisible = true;
			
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
				Ch.ValueAxis.TickLabels.Font.Size = 5;
				Ch.ValueAxis.MajorGridLines.IsVisible = false;
								
			
				Ch.CategoryAxis.TickLabels.Font.Size = 5;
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

			MemoryStream ms = new MemoryStream();
			Ch.ToImage(ms, ImageFormat.Emf);			
			return ms;
		}

		#endregion

		#region // Properties 


		
		
		#region chart related properties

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

		


		



		#endregion
		#region word related properties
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
		#endregion

		#region data related properties		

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

		#endregion
		

		public string QueryAppendix
		{
			get{ return queryAppendix; }
			set{ queryAppendix = value; }
		}

		public override void Accept(IVisitor visitor)
		{
			visitor.Visit(this);
		}
		#endregion

		#region utility functions

		public DataTable InnerJoin (DataTable First, DataTable Second, DataColumn[] FJC, DataColumn[] SJC)
		{
			//Create Empty Table
			DataTable table = new DataTable("Join");

			// Use a DataSet to leverage DataRelation
			using(DataSet ds = new DataSet())
			{
				//Add Copy of Tables
				ds.Tables.AddRange(new DataTable[]{First.Copy(),Second.Copy()});
					
				//Identify Joining Columns from First
				DataColumn[] parentcolumns = new DataColumn[FJC.Length];
				for(int i = 0; i < parentcolumns.Length; i++)
				{
					parentcolumns[i] = ds.Tables[0].Columns[FJC[i].ColumnName];
				}

				//Identify Joining Columns from Second
				DataColumn[] childcolumns = new DataColumn[SJC.Length];

				for(int i = 0; i < childcolumns.Length; i++)
				{
					childcolumns[i] = ds.Tables[1].Columns[SJC[i].ColumnName];
				}

				//Create DataRelation
				DataRelation r = new DataRelation(string.Empty,parentcolumns,childcolumns,false);
				ds.Relations.Add(r);

				//Create Columns for JOIN table
				for(int i = 0; i < First.Columns.Count; i++)
				{
					table.Columns.Add(First.Columns[i].ColumnName, First.Columns[i].DataType);
				}

				for(int i = 0; i < Second.Columns.Count; i++)
				{
					//Beware Duplicates
					if(!table.Columns.Contains(Second.Columns[i].ColumnName))
						table.Columns.Add(Second.Columns[i].ColumnName, Second.Columns[i].DataType);
					else
						table.Columns.Add(Second.Columns[i].ColumnName + "_Second", Second.Columns[i].DataType);
				}
				//Loop through First table
				table.BeginLoadData();
				foreach(DataRow firstrow in ds.Tables[0].Rows)
				{
					//Get "joined" rows
					DataRow[] childrows = firstrow.GetChildRows(r);
					if(childrows != null && childrows.Length > 0)
					{
						object[] parentarray = firstrow.ItemArray; 
						foreach(DataRow secondrow in childrows)
						{
							object[] secondarray = secondrow.ItemArray;
							object[] joinarray = new object[parentarray.Length+secondarray.Length];
							Array.Copy(parentarray,0,joinarray,0,parentarray.Length);
							Array.Copy(secondarray,0,joinarray,parentarray.Length,secondarray.Length);
							table.LoadDataRow(joinarray,true);
						}
					}
				}
				table.EndLoadData();
			}
			return table;
		}
		

		public DataTable InnerJoinDataTable (DataTable First, DataTable Second, DataColumn FJC, DataColumn SJC)
		{
			return InnerJoin(First, Second, new DataColumn[]{FJC}, new DataColumn[]{SJC});
		}
		public DataTable InnerJoinDataTable (DataTable First, DataTable Second, string FJC, string SJC)
		{
			return InnerJoin(First, Second, new DataColumn[]{First.Columns[FJC]}, new DataColumn[]{Second.Columns[SJC]});
		}

		public DataTable LeftJoin (DataTable First, DataTable Second, DataColumn[] FJC, DataColumn[] SJC) 
		{ 
			//Create Empty Table 
			DataTable table = new DataTable("Join"); 

			// Use a DataSet to leverage DataRelation 
			using(DataSet ds = new DataSet()) 
			{ 
				//Add Copy of Tables 
				ds.Tables.AddRange(new DataTable[]{First.Copy(),Second.Copy()}); 

				//Identify Joining Columns from First 
				DataColumn[] parentcolumns = new DataColumn[FJC.Length]; 

				for(int i = 0; i < parentcolumns.Length; i++) 
				{ 
					parentcolumns[i] = ds.Tables[0].Columns[FJC[i].ColumnName]; 
				} 

				//Identify Joining Columns from Second 
				DataColumn[] childcolumns = new DataColumn[SJC.Length]; 

				for(int i = 0; i < childcolumns.Length; i++) 
				{ 
					childcolumns[i] = ds.Tables[1].Columns[SJC[i].ColumnName]; 
				} 

				//Create DataRelation 
				DataRelation r = new DataRelation(string.Empty,parentcolumns,childcolumns,false); 
				ds.Relations.Add(r); 

				//Create Columns for JOIN table 
				for(int i = 0; i < First.Columns.Count; i++) 
				{ 
					table.Columns.Add(First.Columns[i].ColumnName, First.Columns[i].DataType); 
				} 

				for(int i = 0; i < Second.Columns.Count; i++) 
				{ 
					//Beware Duplicates 
					if(!table.Columns.Contains(Second.Columns[i].ColumnName)) 
						table.Columns.Add(Second.Columns[i].ColumnName, Second.Columns[i].DataType); 
					else 
						table.Columns.Add(Second.Columns[i].ColumnName + "_Second", Second.Columns[i].DataType); 
				} 


				//Loop through First table 
				table.BeginLoadData(); 

				foreach(DataRow firstrow in ds.Tables[0].Rows) 
				{ 
					//Get "joined" rows 
					DataRow[] childrows = firstrow.GetChildRows(r); 
					if(childrows != null && childrows.Length > 0) 
					{ 
						object[] parentarray = firstrow.ItemArray; 
						foreach(DataRow secondrow in childrows) 
						{ 
							object[] secondarray = secondrow.ItemArray; 
							object[] joinarray = new object[parentarray.Length+secondarray.Length]; 
							Array.Copy(parentarray,0,joinarray,0,parentarray.Length); 
							Array.Copy(secondarray,0,joinarray,parentarray.Length,secondarray.Length); 
							table.LoadDataRow(joinarray,true); 
						} 
					} 
					else 
					{ 
						object[] parentarray = firstrow.ItemArray; 
						object[] joinarray = new object[parentarray.Length]; 
						Array.Copy(parentarray,0,joinarray,0,parentarray.Length); 
						table.LoadDataRow(joinarray,true); 
					} 
				} 
				table.EndLoadData(); 
			} 

			return table; 
		} 
			
		public DataTable LeftJoinDataTable (DataTable First, DataTable Second, string FJC, string SJC) 
		{ 
			return LeftJoin(First, Second, new DataColumn[]{First.Columns[FJC]}, new DataColumn[]{First.Columns[SJC]}); 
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


		#endregion
	}
	#endregion
}
