/*
 * NdbReport
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbReportWord.cs 2     6/07/13 11:33a Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;

using Aspose.Words;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{
	/// <summary>
	/// Summary description for NdbReportWord.
	/// </summary>
	public abstract  class NdbReportWord : IDisposable
	{
		protected const string FOOTER_LEFT = @"&""Arial""&06Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
		protected const string FOOTER_CENTER = @"&""Arial""&C&06Page &P of &N";
		protected const string FOOTER_RIGHT = @"&""Arial""&R&06Generated: ";

		protected string _reportName;
		protected string _templateFileName;
		protected string _locationIn, _locationList, _timeIn, _timeList, _elementList, _projectIn;
		protected int[]  _timeArray;
		protected string _ratio;
		protected string _remark;
		protected string _adjustedFactor;
		protected string _inflatedFactor;
		protected string _fiscalYear;
		protected string _fiscalQuarter;
		protected string _dataBaseName;
		protected Ndb8.Business.User _ndbUser;

		//protected SAExcelTemplateDotNet xlw = new SAExcelTemplateDotNet();
		//protected SAExcelApplication xlApp;

		protected Document doc;


		protected Lookup lookup = new Lookup();
		
		public NdbReportWord()
		{
			//
			// TODO: Add constructor logic here
			//
		}

		public NdbReportWord(string reportName, string templateFileName, string locationIn, string timeIn, string elementList) 
		{
			this.ReportName = reportName;
			this.TemplateFileName = templateFileName;
			this.LocationIn = locationIn;
			this.TimeIn = timeIn;
			this.ElementList = elementList;
		}
		
		public NdbReportWord(string reportName, string templateFileName, string locationIn, string timeIn, string projectIn, string elementList) 
		{
			this.ReportName = reportName;
			this.TemplateFileName = templateFileName;
			this.LocationIn = locationIn;
			this.TimeIn = timeIn;
			this.ProjectIn = projectIn;
			this.ElementList = elementList;
		}

		~NdbReportWord() 
		{
			Dispose();
		}

		public void Dispose() 
		{
			try 
			{
				System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
			} 
			catch {}
		}

		public string ReportName 
		{
			get { return _reportName; }
			set { _reportName = value; }
		}

		public string TemplateFileName 
		{
			get { return _templateFileName; }
			set { _templateFileName = value; }
		}

		public string LocationIn 
		{
			get { return _locationIn; }
			set { _locationIn = value; }
		}

		public string LocationList 
		{
			get { GetLocationList(); return _locationList; }
			set { _locationList = value; }
		}

		public string TimeIn 
		{
			get { return _timeIn; }
			set 
			{ 
				_timeIn = value; 
				GetTimeList();
			}
		}

		public string TimeList 
		{
			get { return _timeList; }
			set { _timeList = value; }
		}

		public int[] TimeArray 
		{
			get { return _timeArray; }
			set { _timeArray = value; }
		}

		public string ElementList 
		{
			get { return _elementList; }
			set { _elementList = value; }
		}

		public string ProjectIn 
		{
			get { return _projectIn; }
			set { _projectIn = value; }
		}

		public string Ratio 
		{
			get { return _ratio; }
			set { _ratio = value; }
		}

		public string Remark 
		{
			get { return _remark; }
			set { _remark = value; }
		}

		public string AdjustedFactor 
		{
			get { return _adjustedFactor; }
			set { _adjustedFactor = value; }
		}

		public string InflatedFactor 
		{
			get { return _inflatedFactor; }
			set { _inflatedFactor = value; }
		}

		public string FiscalYear
		{
			get { return _fiscalYear; }
			set { _fiscalYear = value; }
		}

		public string FiscalQuarter
		{
			get { return _fiscalQuarter; }
			set { _fiscalQuarter = value; }
		}

		

		public string DataBaseName 
		{
			get { return _dataBaseName; }
			set { _dataBaseName = value; }
		}

		public Ndb8.Business.User NdbUser
		{
			get { return _ndbUser; }
			set { _ndbUser = value; }
		}

		public void SetFooter() 
		{
			//xlApp.Worksheets[1].PageSetup.LeftFooter = FOOTER_LEFT;
			//xlApp.Worksheets[1].PageSetup.CenterFooter = FOOTER_CENTER;
			//xlApp.Worksheets[1].PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
			//xlApp.Worksheets[1].Cells[1,1].Value = xlApp.Worksheets[1].Cells[1,1].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));

		}


		abstract public Document GenerateWordDocument();
		
		abstract protected void GetTimeList();
		abstract protected void GetLocationList();
	}
}



