/*
 * NdbConfiguration
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/NdbQuery.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Collections;
using System.Text;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business.Query {

	public class Test {
		public Test() {
		}

		[STAThread]
		static void Main(string[] args) {

			Console.WriteLine("TestHL");

			//string elist = "1234:M:FSP, 1235:M:FSP, 1235:B:CA, 2001:M:FSP, 3001:B:FS, 3002:P:FSP.FSPO1.FS";
			//string elist = "1710:M:FSP, 1732:M:FSP, 1711:B:FS, 3056, 1761, 1762, 1733";
			//string tlist = "2000, 2001, 2000Q1, 2001Q1";
			//string llist = "0, 11, 0192501";
			//string tlist = "199910,199909,1998,199810,";
			string elist = "1710, 1732, 1711, 1761, 1762, 1763";
			string tlist = "200108, 200109, 2001Q4, 2001";
			string llist = "0";

			NdbQuery m = new NdbQuery("", elist, tlist, llist);
			string sql = m.Sql + "SELECT * FROM @MeasureTime";
			System.Diagnostics.Debug.WriteLine(sql);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			
			Console.WriteLine("Tables: " + ds.Tables.Count.ToString());
			Console.WriteLine("RowCount: " + ds.Tables[0].Rows.Count.ToString());
			
			foreach (DataRow dr in ds.Tables[0].Rows) {
				Console.WriteLine(dr[0].ToString());
			}

			Console.ReadLine();

		}
	}

	/// <summary>
	/// Summary description for NdbQuery.
	/// </summary>
	public class NdbQuery {

		private string ndbDatabaseString;
		private string elementProgramString, elementString, timeString, locationString;
		private string elementLowestString;
		private ArrayList elementArray, timeArray, locationArray, elementHighLevelArray, elementMidLevelArray;//, elementLowestArray
		
		// Add by Francis Zhu on 10/16/2007
		private ArrayList elementAggregationLevelArray;
		// end

		private SortedList partitionArray;
		private NdbDatabase ndbDatabase;
		private int cutoffCYMonth;

		//CER1780 added by Shanyu Zheng 10/18/2010
		private int CSFPCutoffMonth;
		private int CSFPYear;		
		private int CSFPQuarter;
		private int CSFPMonth;		
	    


		private string elementMainProgramString, elementBenefitString, elementSubProgramString;
		private string locationRegionString, locationStateString, locationAgencyString;//locationUSString, 
		private string timeYearString, timeQuarterString, timeMonthString;

	//	bool hasMainProgram, hasBenefit;//, hasSubProgram;
		bool hasUS, hasRegion, hasState, hasAgency;
		bool hasYear, hasQuarter, hasMonth;
		public bool IsTotal, IsSS3, IsSC4, IsSC5, IsSS1, IsMQ;		//CER 1633 for SS3 report only and CR 2186, 2243
        public bool IsSS6 = false; // fix SS6, FY total not correct for PTD elements

        private char[] delimiterList = {','};
		private char[] delimiterProgram = {':'};

		private string sql = "";

		private NdbQueryDataAccess da = new NdbQueryDataAccess();

		public NdbQuery() {
		}

		public NdbQuery(string ndbDatabaseString, string elementProgramString, string timeString, string locationString) {
			this.NdbDatabaseString = ndbDatabaseString;
			this.ElementProgram = CleanString(elementProgramString);
			this.Time = CleanString(timeString);
			this.Location = CleanString(locationString);
			this.CutoffCYMonth = 0;
			this.CSFPCutoffMonth=GetNdbCutOffTime(NdbDatabaseString);
			GetCSFPCutoff(CSFPCutoffMonth);
			
		}

		public NdbQuery(string ndbDatabaseString, string elementProgramString, string timeString, string locationString, int cutoffCYMonth) {
			this.NdbDatabaseString = ndbDatabaseString;
			this.ElementProgram = CleanString(elementProgramString);
			this.Time = CleanString(timeString);
			this.Location = CleanString(locationString);
			this.CutoffCYMonth = cutoffCYMonth;
			this.CSFPCutoffMonth=GetNdbCutOffTime(NdbDatabaseString);
            GetCSFPCutoff(CSFPCutoffMonth);			
			
		}

		public string NdbDatabaseString {
			get {return ndbDatabaseString;}
			set {
				ndbDatabaseString = value;
				ndbDatabase = new NdbDatabase(ndbDatabaseString);
			}
		}

		public NdbDatabase NdbDatabase {
			get {return ndbDatabase;}
		}

		public string SqlDatabase {
			/*
			get {
				switch (ndbDatabaseString) {
					case NdbConstant.DB_PRELOAD:
						return "S2";
					case NdbConstant.DB_PUBLIC:
						return "S3";
					case NdbConstant.DB_GREENSHEETS:
						return "S4";
					case NdbConstant.DB_YEAREND:
						return "S2";
					default:
						return "Pdb";
				}
			}
			*/
			get {return ndbDatabase.SqlDatabase;}
		}

		public string ElementProgram {
			get {return elementProgramString;}
			set {
				elementProgramString = value;
				elementHighLevelArray = new ArrayList();
				elementMidLevelArray = new ArrayList();
				// Added by Francis Zhu on 10/16/2007
				elementAggregationLevelArray = new ArrayList();
				
				// Modified by Francis Zhu on 10/16/2007
				//da.GetElementLowestArray(elementProgramString, ref elementLowestString, ref elementHighLevelArray, ref elementMidLevelArray);
				da.GetElementLowestArray(elementProgramString, ref elementLowestString, ref elementHighLevelArray, ref elementMidLevelArray, ref elementAggregationLevelArray);
			}
		}

		public string Time {
			get {return timeString;}
			set {timeString = value;}
		}

		public string Location {
			get {return locationString;}
			set {locationString = value;}
		}

		public string Element {
			get {return elementString;}
		}

		public string ElementLowest {
			get {return elementLowestString;}
		}

		public ArrayList ElementHighLevelArray {
			get {return elementHighLevelArray;}
		}

		public ArrayList ElementMidLevelArray {
			get {return elementMidLevelArray;}
		}
		// Added by Francis Zhu on 10/16/2007
		public ArrayList ElementAggregationLevelArray 
		{
			get {return elementAggregationLevelArray;}
		}

		public ArrayList ElementArray {
			get {return elementArray;}
		}

//		public ArrayList ElementLowestArray {
//			get {return elementLowestArray;}
//		}

		public ArrayList TimeArray {
			get {return timeArray;}
		}

		public ArrayList LocationArray {
			get {return locationArray;}
		}

		public SortedList PartitionArray {
			get {return partitionArray;}
		}

		public int CutoffCYMonth {
			get {return cutoffCYMonth;}
			set {cutoffCYMonth = value;}
		}

		public string Sql {
			get {
				if (sql.Length == 0) {
					DecodeParameter();
					sql = GenerateSql();
				}
				return sql;
			}
		}

		private string CleanString(string str) {
			string s = str.Trim().Replace(" ", "");
			return s.EndsWith(",") ? s.Substring(0, s.Length - 1) : s;
		}


		public void DecodeParameter(){
			DecodeParameter(false);
		}

		public void DecodeParameter(bool isAccumulate){
			DecodeTimeList(isAccumulate);
			DecodeLocationList();
			DecodeElementList();

		}

		public void DecodeElementList(){
				elementArray = new ArrayList();
				partitionArray = new SortedList();

				//Element
				StringBuilder elementStr = new StringBuilder();
				StringBuilder elementMainProgramStr = new StringBuilder();
				StringBuilder elementBenefitStr = new StringBuilder();
				StringBuilder elementSubProgramStr = new StringBuilder();

				string[] eachElement = elementLowestString.Split(delimiterList);
				for (int i=0; i < eachElement.Length; i++) {
					string[] each = eachElement[i].Split(delimiterProgram);
					Element e;
					if (each.Length > 1) {
						e = new Element(Convert.ToInt64(each[0]), each[1], each[2]);
					} else {
						e = new Element(Convert.ToInt64(each[0]));
					}
					elementArray.Add(e);

					//Create ElementString
					elementStr.Append(e.ElementId.ToString() + ",");
                    
					switch (e.ProgramGroupType) {
						case NdbConstant.ProgramMainProgram:
						case "":
							//hasMainProgram = true;
							elementMainProgramStr.Append(e.ElementId.ToString() + ",");
							break;
						case NdbConstant.ProgramBenefit:
							//hasBenefit = true;
							elementBenefitStr.Append(e.ElementId.ToString() + ",");
							break;
						case NdbConstant.ProgramSubProgram:
							//hasSubProgram = true;
							elementSubProgramStr.Append(e.ElementId.ToString() + ",");
							break;
						// CER:1532; Edited by: MAbuAmara; 
						case "C":
							elementSubProgramStr.Append(e.ElementId.ToString() + ",");
							break;
					}

					//Add PartitionArray
					if (!partitionArray.ContainsKey(e.PartitionName)) {
						partitionArray.Add(e.PartitionName, e.PartitionName);
					}
				}

				elementString = CleanString(elementStr.ToString());
				elementMainProgramString = CleanString(elementMainProgramStr.ToString());
				elementBenefitString = CleanString(elementBenefitStr.ToString());
				elementSubProgramString = CleanString(elementSubProgramStr.ToString());

				//Modify PartitionArray
				IList listPartition = partitionArray.GetKeyList();
				for (int i=0; i < listPartition.Count; i++) {
					//StringBuilder partitionStr = new StringBuilder();
					StringBuilder elementProgramStr = new StringBuilder();
					elementStr = new StringBuilder();
					elementMainProgramStr = new StringBuilder();
					elementBenefitStr = new StringBuilder();
					elementSubProgramStr = new StringBuilder();
					for (int j=0; j < elementArray.Count; j++) {
						Element e = (Element)elementArray[j];
						if (e.PartitionName == (String)listPartition[i]) {
							elementStr.Append(e.ElementId.ToString() + ",");
							elementProgramStr.Append(e.ElementId.ToString() + ":" + e.ProgramGroupType + ":" + e.ProgramGroup + ",");
							switch (e.ProgramGroupType) {
								case NdbConstant.ProgramMainProgram:
									elementMainProgramStr.Append(e.ElementId.ToString() + ",");
									break;
								case NdbConstant.ProgramBenefit:
									elementBenefitStr.Append(e.ElementId.ToString() + ",");
									break;
								case NdbConstant.ProgramSubProgram:
									elementSubProgramStr.Append(e.ElementId.ToString() + ",");
									break;
								
								// CER:1532; Edited by: MAbuAmara; 
								case "C":
									elementSubProgramStr.Append(e.ElementId.ToString() + ",");
									break;
							}
						}
						/*
						if ((String)listPartition[i] == ((Element)elementArray[e]).PartitionName) {
							partitionStr.Append(((Element)elementArray[e]).ElementId.ToString() + ",");
						}
						*/
					}
					ElementPartition ep = new ElementPartition();
					ep.PartitionName = (String)listPartition[i];
					ep.ElementString = CleanString(elementStr.ToString());
					ep.ElementProgramString = CleanString(elementProgramStr.ToString());
					ep.ElementMainProgramString = CleanString(elementMainProgramStr.ToString());
					ep.ElementBenefitString = CleanString(elementBenefitStr.ToString());
					ep.ElementSubProgramString = CleanString(elementSubProgramStr.ToString());
					partitionArray.SetByIndex(partitionArray.IndexOfKey(listPartition[i].ToString()), ep);
				}

				//PartitionByYear:16, 5, 8, 1
				string[] partitionToYear = {"16", "05", "08", "01"};
				for (int p=0; p < partitionToYear.Length; p++) {
					for (int t=0; t < timeArray.Count; t++) {
						if (partitionArray.ContainsKey(partitionToYear[p])) {

							//Comment this line using the following two lines 
							//Commented by SZheng 
							//string partitionName = partitionToYear[p] + ((Time)timeArray[t]).FiscalYear;

                            //Add the following two lines 
							//Commented by SZheng 
							int yearPart = ((Time)timeArray[t]).FiscalYear;
							string partitionName = partitionToYear[p] + ((yearPart >=NdbConstant.DB_FIRSTYEAR)?yearPart:NdbConstant.DB_FIRSTYEAR);

							//ElementPartition ep = partitionArray.GetByIndex(partitionArray.IndexOfKey(partitionToYear[p]));
							if (!partitionArray.ContainsKey(partitionName)) {
								//partitionArray.Add(partitionName, (String)partitionArray.GetByIndex(partitionArray.IndexOfKey(partitionToYear[p])));
								partitionArray.Add(partitionName, (ElementPartition)partitionArray.GetByIndex(partitionArray.IndexOfKey(partitionToYear[p])));
							}
						}
					}
					partitionArray.Remove(partitionToYear[p]);
				}	
		}

		public void DecodeTimeList(bool isAccumulate){

			timeArray = new ArrayList();

			StringBuilder timeYearStr = new StringBuilder();
			StringBuilder timeQuarterStr = new StringBuilder();
			StringBuilder timeMonthStr = new StringBuilder();

			string[] eachTime = timeString.Split(delimiterList);
			for (int i=0; i < eachTime.Length; i++) {
				Time thisTime = new Time(eachTime[i]);
                //Comment this line (DB_FIRSTYEAR=1989)
				//Commented by SZheng 
				//if (thisTime.FiscalYear >= NdbConstant.DB_FIRSTYEAR) {

				//Add a new line to let start year from 1980(DB_EXTENDYEAR=1980). 
				//Commented by SZheng 
				if (thisTime.FiscalYear >= NdbConstant.DB_EXTENDYEAR){
					timeArray.Add(thisTime);
					switch (thisTime.TimeLevel) {
						case TimeLevelEnum.Year :
							hasYear = true;
							timeYearStr.Append(thisTime.FiscalYear.ToString() + ",");
							break;
						case TimeLevelEnum.Quarter :
							hasQuarter = true;
							if (isAccumulate)
								timeQuarterStr.Append("(M.FiscalYear = " + thisTime.FiscalYear.ToString() + " AND M.FiscalQuarter <= " + thisTime.FiscalQuarter.ToString() + ") OR ");
							else
								timeQuarterStr.Append("(M.FiscalYear = " + thisTime.FiscalYear.ToString() + " AND M.FiscalQuarter = " + thisTime.FiscalQuarter.ToString() + ") OR ");
							break;
						case TimeLevelEnum.Month :
							hasMonth = true;
							if (isAccumulate)
								timeMonthStr.Append("(M.FiscalYear = " + thisTime.FiscalYear.ToString() + " AND M.FiscalMonth <= " + thisTime.FiscalMonth.ToString() + ") OR ");
							else
								timeMonthStr.Append("(M.FiscalYear = " + thisTime.FiscalYear.ToString() + " AND M.FiscalMonth = " + thisTime.FiscalMonth.ToString() + ") OR ");
							break;
					}
				}
			}
			timeYearString = (timeYearStr.Length > 0 ) ? "FiscalYear IN (" + CleanString(timeYearStr.ToString()) + ")" : "";
			timeQuarterString = (timeQuarterStr.Length > 0) ? "(" + timeQuarterStr.Remove(timeQuarterStr.Length - 4, 4).ToString() + ")" : "";
			timeMonthString = (timeMonthStr.Length > 0) ? "(" + timeMonthStr.Remove(timeMonthStr.Length - 4, 4).ToString() + ")" : "";
		}

		public void DecodeLocationList(){

			locationArray = new ArrayList();

			StringBuilder locationRegionStr = new StringBuilder();
			StringBuilder locationStateStr = new StringBuilder();
			StringBuilder locationAgencyStr = new StringBuilder();

			string[] eachLocation = locationString.Split(delimiterList);
			for (int i=0; i < eachLocation.Length; i++) {
				Location thisLocation = new Location(Convert.ToInt64(eachLocation[i]));
				locationArray.Add(thisLocation);
				switch (thisLocation.LocationLevel) {
					case LocationLevelEnum.US :
						hasUS = true;
						break;
					case LocationLevelEnum.Region :
						hasRegion = true;
						locationRegionStr.Append(thisLocation.LocationId.ToString() + ",");
						break;
					case LocationLevelEnum.State :
						hasState = true;
						locationStateStr.Append(thisLocation.LocationId.ToString() + ",");
						break;
					case LocationLevelEnum.Agency :
						hasAgency = true;
						locationAgencyStr.Append("'" + eachLocation[i].ToString() + "',");
						break;
				}
			}
			locationRegionString = (locationRegionStr.Length > 0) ? "RegionId IN (" + CleanString(locationRegionStr.ToString()) + ")" : "";
			locationStateString = (locationStateStr.Length > 0) ? "StateId IN (" + CleanString(locationStateStr.ToString()) + ")" : "";
			locationAgencyString = (locationAgencyStr.Length > 0) ? "AgencyId IN (" + CleanString(locationAgencyStr.ToString()) + ")" : "";

		}

		
	/*	public void DecodeParameter1(bool isAccumulate) {
			elementArray = new ArrayList();
			timeArray = new ArrayList();
			locationArray = new ArrayList();
			partitionArray = new SortedList();

			//Element
			StringBuilder elementStr = new StringBuilder();
			StringBuilder elementMainProgramStr = new StringBuilder();
			StringBuilder elementBenefitStr = new StringBuilder();
			StringBuilder elementSubProgramStr = new StringBuilder();

			string[] eachElement = elementLowestString.Split(delimiterList);
			for (int i=0; i < eachElement.Length; i++) {
				string[] each = eachElement[i].Split(delimiterProgram);
				Element e;
				if (each.Length > 1) {
					e = new Element(Convert.ToInt64(each[0]), each[1], each[2]);
				} else {
					e = new Element(Convert.ToInt64(each[0]));
				}
				elementArray.Add(e);

				//Create ElementString
				elementStr.Append(e.ElementId.ToString() + ",");
				switch (e.ProgramGroupType) {
					case NdbConstant.ProgramMainProgram:
					case "":
						hasMainProgram = true;
						elementMainProgramStr.Append(e.ElementId.ToString() + ",");
						break;
					case NdbConstant.ProgramBenefit:
						hasBenefit = true;
						elementBenefitStr.Append(e.ElementId.ToString() + ",");
						break;
					case NdbConstant.ProgramSubProgram:
						hasSubProgram = true;
						elementSubProgramStr.Append(e.ElementId.ToString() + ",");
						break;
				}

				//Add PartitionArray
				if (!partitionArray.ContainsKey(e.PartitionName)) {
					partitionArray.Add(e.PartitionName, e.PartitionName);
				}
			}

			elementString = CleanString(elementStr.ToString());
			elementMainProgramString = CleanString(elementMainProgramStr.ToString());
			elementBenefitString = CleanString(elementBenefitStr.ToString());
			elementSubProgramString = CleanString(elementSubProgramStr.ToString());

			//Time
			StringBuilder timeYearStr = new StringBuilder();
			StringBuilder timeQuarterStr = new StringBuilder();
			StringBuilder timeMonthStr = new StringBuilder();

			string[] eachTime = timeString.Split(delimiterList);
			for (int i=0; i < eachTime.Length; i++) {
				Time thisTime = new Time(eachTime[i]);
				if (thisTime.FiscalYear >= NdbConstant.DB_FIRSTYEAR) {
					timeArray.Add(thisTime);
					switch (thisTime.TimeLevel) {
						case TimeLevelEnum.Year :
							hasYear = true;
							timeYearStr.Append(thisTime.FiscalYear.ToString() + ",");
							break;
						case TimeLevelEnum.Quarter :
							hasQuarter = true;
							timeQuarterStr.Append("(FiscalYear = " + thisTime.FiscalYear.ToString() + " AND FiscalQuarter = " + thisTime.FiscalQuarter.ToString() + ") OR ");
							break;
						case TimeLevelEnum.Month :
							hasMonth = true;
							timeMonthStr.Append("(FiscalYear = " + thisTime.FiscalYear.ToString() + " AND FiscalMonth = " + thisTime.FiscalMonth.ToString() + ") OR ");
							break;
					}
				}
			}
			timeYearString = (timeYearStr.Length > 0 ) ? "FiscalYear IN (" + CleanString(timeYearStr.ToString()) + ")" : "";
			timeQuarterString = (timeQuarterStr.Length > 0) ? "(" + timeQuarterStr.Remove(timeQuarterStr.Length - 4, 4).ToString() + ")" : "";
			timeMonthString = (timeMonthStr.Length > 0) ? "(" + timeMonthStr.Remove(timeMonthStr.Length - 4, 4).ToString() + ")" : "";

			//Location
			//StringBuilder locationUSStr = new StringBuilder();
			StringBuilder locationRegionStr = new StringBuilder();
			StringBuilder locationStateStr = new StringBuilder();
			StringBuilder locationAgencyStr = new StringBuilder();

			string[] eachLocation = locationString.Split(delimiterList);
			for (int i=0; i < eachLocation.Length; i++) {
				Location thisLocation = new Location(Convert.ToInt64(eachLocation[i]));
				locationArray.Add(thisLocation);
				switch (thisLocation.LocationLevel) {
					case LocationLevelEnum.US :
						hasUS = true;
						break;
					case LocationLevelEnum.Region :
						hasRegion = true;
						locationRegionStr.Append(thisLocation.LocationId.ToString() + ",");
						break;
					case LocationLevelEnum.State :
						hasState = true;
						locationStateStr.Append(thisLocation.LocationId.ToString() + ",");
						break;
					case LocationLevelEnum.Agency :
						hasAgency = true;
						locationAgencyStr.Append("'" + eachLocation[i].ToString() + "',");
						break;
				}
			}
			locationRegionString = (locationRegionStr.Length > 0) ? "RegionId IN (" + CleanString(locationRegionStr.ToString()) + ")" : "";
			locationStateString = (locationStateStr.Length > 0) ? "StateId IN (" + CleanString(locationStateStr.ToString()) + ")" : "";
			locationAgencyString = (locationAgencyStr.Length > 0) ? "AgencyId IN (" + CleanString(locationAgencyStr.ToString()) + ")" : "";

			//Modify PartitionArray
			IList listPartition = partitionArray.GetKeyList();
			for (int i=0; i < listPartition.Count; i++) {
				//StringBuilder partitionStr = new StringBuilder();
				StringBuilder elementProgramStr = new StringBuilder();
				elementStr = new StringBuilder();
				elementMainProgramStr = new StringBuilder();
				elementBenefitStr = new StringBuilder();
				elementSubProgramStr = new StringBuilder();
				for (int j=0; j < elementArray.Count; j++) {
					Element e = (Element)elementArray[j];
					if (e.PartitionName == (String)listPartition[i]) {
						elementStr.Append(e.ElementId.ToString() + ",");
						elementProgramStr.Append(e.ElementId.ToString() + ":" + e.ProgramGroupType + ":" + e.ProgramGroup + ",");
						switch (e.ProgramGroupType) {
							case NdbConstant.ProgramMainProgram:
								elementMainProgramStr.Append(e.ElementId.ToString() + ",");
								break;
							case NdbConstant.ProgramBenefit:
								elementBenefitStr.Append(e.ElementId.ToString() + ",");
								break;
							case NdbConstant.ProgramSubProgram:
								elementSubProgramStr.Append(e.ElementId.ToString() + ",");
								break;
						}
					}
					//
				//	if ((String)listPartition[i] == ((Element)elementArray[e]).PartitionName) {
				//		partitionStr.Append(((Element)elementArray[e]).ElementId.ToString() + ",");
				//	}
				//	
				}
				ElementPartition ep = new ElementPartition();
				ep.PartitionName = (String)listPartition[i];
				ep.ElementString = CleanString(elementStr.ToString());
				ep.ElementProgramString = CleanString(elementProgramStr.ToString());
				ep.ElementMainProgramString = CleanString(elementMainProgramStr.ToString());
				ep.ElementBenefitString = CleanString(elementBenefitStr.ToString());
				ep.ElementSubProgramString = CleanString(elementSubProgramStr.ToString());
				partitionArray.SetByIndex(partitionArray.IndexOfKey(listPartition[i].ToString()), ep);
			}

			//PartitionByYear: 25, 16, 26, 5, 8, 1
			string[] partitionToYear = {"25", "16", "26", "05", "08", "01"};
			for (int p=0; p < partitionToYear.Length; p++) {
				for (int t=0; t < timeArray.Count; t++) {
					if (partitionArray.ContainsKey(partitionToYear[p])) {
						string partitionName = partitionToYear[p] + ((Time)timeArray[t]).FiscalYear;
						//ElementPartition ep = partitionArray.GetByIndex(partitionArray.IndexOfKey(partitionToYear[p]));
						if (!partitionArray.ContainsKey(partitionName)) {
							//partitionArray.Add(partitionName, (String)partitionArray.GetByIndex(partitionArray.IndexOfKey(partitionToYear[p])));
							partitionArray.Add(partitionName, (ElementPartition)partitionArray.GetByIndex(partitionArray.IndexOfKey(partitionToYear[p])));
						}
					}
				}
				partitionArray.Remove(partitionToYear[p]);
			}

		}*/

		public string GenerateSql(){
			return GenerateSql(false, false);
		}

		public string GenerateSql(bool isForSSReport, bool isAccumulate) {
			string sqlLocation = AggregateLocation(isForSSReport);
			string sqlMidLevel = MidLevelCalculation();
			string sqlAggregateTime = AggregateTime(isAccumulate);
			
			// Added by Francis on 10/16/2007
			string sqlAggregationLevel = AggregationLevelCalculation();
			// end of adding

			string sqlHighLevel = HighLevelCalculation();

			string sqlRemoveUnUsedElements = @"

				DELETE FROM @MeasureTime 
				WHERE (CAST(ElementId AS VARCHAR(10)) + ':' + RTrim(ISNULL(ProgramGroupType,'')) +':' + RTrim(ISNULL(ProgramGroup,''))) NOT IN  (SELECT CAST(ElementId AS VARCHAR(10)) + ':' + RTrim(ISNULL(ProgramGroupType,'')) +':' + RTrim(ISNULL(ProgramGroup,'')) FROM  FSplitElement('"
				+this.ElementProgram
				+ "')) ";

			StringBuilder finalSql= new StringBuilder();
			if (sqlLocation.Length > 0) {
				// Modified by Francis Zhu to add sqlAggregationLevel
                //finalSql.Append(sqlLocation + sqlMidLevel + sqlAggregateTime + sqlHighLevel + sqlRemoveUnUsedElements);
				finalSql.Append(sqlLocation + sqlMidLevel + sqlAggregateTime + sqlAggregationLevel + sqlHighLevel + sqlRemoveUnUsedElements); 
				
			} else {
				finalSql.Append(sqlAggregateTime+ sqlRemoveUnUsedElements);
			}

			finalSql.Replace("$PPROGRAMID$", ((isForSSReport==true)? "P.ProgramId, ":""));
			finalSql.Replace("$MPROGRAMID$", ((isForSSReport==true)? "M.ProgramId, ":""));
            finalSql.Replace("$FinalPROGRAMID$", ((isForSSReport==true)? "case when M.ElementID in (select elementID from TElement " +
              " where GroupByProgramID is not null) Then (select GroupByProgramID from TElement TE  where M.ElementID=TE.elementID) else M.ProgramID end, ":""));
			finalSql.Replace("$PROGRAMID$", ((isForSSReport==true)? "ProgramId, ":""));
			finalSql.Replace("$PROGRAMIDDECLARE$", ((isForSSReport==true)? " ProgramId VARCHAR(30) NULL, ":""));
            finalSql.Replace("$HighPROGRAMID$",  ((isForSSReport==true)? "case when M.ToElementId in (select elementID from TElement  where GroupByProgramID is not null) Then (select GroupByProgramID from TElement TE  where M.ToElementID=TE.elementID) else M.ProgramID end,":""));
			finalSql.Replace("$MidPROGRAMID$",  ((isForSSReport==true)? "case when M.ToElementId in (select elementID from TElement  where GroupByProgramID is not null) Then (select GroupByProgramID from TElement TE  where M.ToElementID=TE.elementID) else M.ProgramID end,":""));
			return finalSql.ToString();
		}

		public string GenerateSqlSS() {
			DecodeParameter();
			return GenerateSql(true, false);
		}

		public string GenerateSqlAccumulate() {
			DecodeParameter(true);
			return GenerateSql(false, true);
		}


		//Restrict the time for elements which have Calculation Type "H" because these elements are calculated on the Fly
		//Added by Shanyu Zheng on 01/25/2011 
		public string HighLevelCalculation() 
		{
			StringBuilder sql = new StringBuilder();
			for (int h=0; h < elementHighLevelArray.Count; h++) {
				long eh = Convert.ToInt64((String)elementHighLevelArray[h]);
				string formula = "";
				string select = "";
				string where = "";
				string condition = "";
				da.GetFormula(eh, ref formula, ref select, ref where, ref condition);
				StringBuilder s = new StringBuilder(@"
INSERT INTO @MeasureTime
SELECT E.ElementId, LocationId, AgencyId, StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup,$HighPROGRAMID$ LookupId, 
($FORMULA$) CellValue, 
IsSystemEstimate, IsUserEstimate, 0 IsBlend
FROM (
SELECT $ELEMENTID$ ToElementId, LocationId, AgencyId, StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup,$PROGRAMID$ LookupId, 
Sum(IsSystemEstimate) as IsSystemEstimate, Sum(IsUserEstimate) as isUserEstimate,$SELECT$
FROM @MeasureTime 
WHERE $ELEMENTID$ in 
(
select elementID
from TElementCalculation 
where calculationType='H' and CYMonthStart<=
case 
when len(timeId)=4
then  Timeid+'09' 
when len(timeId)=6 and Substring(timeID,5,1)='Q'
then case 
when SubString(timeID,6,1)='1'
then convert(varchar(6),convert(int,SubString(TimeID,1,4))-1)+'12' 
when SubString(timeID,6,1)='2'
then SubString(TimeID,1,4)+'03' 
when SubString(timeID,6,1)='3'
then SubString(TimeID,1,4)+'06' 
when SubString(timeID,6,1)='4'
then SubString(TimeID,1,4)+'09' 
end 
else TimeId 
end 
and CYMonthEnd>=
case 
when len(timeId)=4
then  Timeid+'09' 
when len(timeId)=6 and Substring(timeID,5,1)='Q'
then case 
when SubString(timeID,6,1)='1'
then convert(varchar(6),convert(int,SubString(TimeID,1,4))-1)+'12' 
when SubString(timeID,6,1)='2'
then SubString(TimeID,1,4)+'03' 
when SubString(timeID,6,1)='3'
then SubString(TimeID,1,4)+'06' 
when SubString(timeID,6,1)='4'
then SubString(TimeID,1,4)+'09' 
end 
else TimeId 
end 
) and ElementId IN ($WHERE$) 
GROUP BY LocationId, AgencyId, StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup,$PROGRAMID$ LookupId
) M 
INNER JOIN TElement E ON E.ElementId = M.ToElementId $CONDITION$
");
				s.Replace("$ELEMENTID$", eh.ToString());
				s.Replace("$FORMULA$", formula);
				s.Replace("$SELECT$", select);
				s.Replace("$WHERE$", where);
				s.Replace("$CONDITION$", condition.Replace("E","M.E"));

				sql.Append(s.ToString());
			}
			return sql.ToString();
		}
		

		//Restrict the time for elements which have Calculation Type "I" because these elements are calculated on the Fly
		//Added by Shanyu Zheng on 01/25/2011 

		public string MidLevelCalculation() {
			StringBuilder sql = new StringBuilder();
			for (int h=0; h < elementMidLevelArray.Count; h++) {
				long eh = Convert.ToInt64((String)elementMidLevelArray[h]);
				string formula = "";
				string select = "";
				string where = "";
				string condition = "";
				da.GetFormula(eh, ref formula, ref select, ref where, ref condition);
				StringBuilder s = new StringBuilder(@"
					INSERT INTO @MeasureLocation
					SELECT E.ElementId, LocationId, AgencyId, StateId, RegionId, FiscalYear, FiscalQuarter, FiscalMonth, CYMonth, ProgramGroupType, ProgramGroup,$MidPROGRAMID$ LookupId, 
					($FORMULA$) CellValue, 
					IsSystemEstimate, IsUserEstimate, 0 IsBlend, E.AggregateMethod, IsS10, IsA9
					FROM (
					SELECT $ELEMENTID$ ToElementId, LocationId, AgencyId, StateId, RegionId, FiscalYear, FiscalQuarter, FiscalMonth, CYMonth, ProgramGroupType, ProgramGroup, $PROGRAMID$ LookupId, 
					IsS10, IsA9, Sum(IsSystemEstimate) as IsSystemEstimate, Sum(IsUserEstimate) as isUserEstimate, $SELECT$
					FROM @MeasureLocation 
					WHERE $ELEMENTID$ in 
(
select elementID
from TElementCalculation 
where calculationType='I' and CYMonthStart<=CYMonth
and CYMonthEnd>=CYMonth
) and ElementId IN ($WHERE$)  
					GROUP BY LocationId, AgencyId, StateId, RegionId, FiscalYear, FiscalQuarter, FiscalMonth, CYMonth, ProgramGroupType, ProgramGroup, $PROGRAMID$ LookupId, 
					IsS10, IsA9
					) M 
					INNER JOIN TElement E ON E.ElementId = M.ToElementId $CONDITION$
				");
				s.Replace("$ELEMENTID$", eh.ToString());
				s.Replace("$FORMULA$", formula);
				s.Replace("$SELECT$", select);
				s.Replace("$WHERE$", where);
				s.Replace("$CONDITION$", condition.Replace("E","M.E"));

				sql.Append(s.ToString());
			}
			return sql.ToString();
		}

		// Added by Francis Zhu on 10/16/2007 for 'C' type calculation
		//Restrict the time for elements which have Calculation Type "C" by Shanyu Zheng on 01/25/2011 
		public string AggregationLevelCalculation() 
		{
			StringBuilder sql = new StringBuilder();
			for (int h=0; h < elementAggregationLevelArray.Count; h++) 
			{	
				long eh = Convert.ToInt64((String)elementAggregationLevelArray[h]);
				string formula = "";
				string select = "";
				string where = "";
				string condition = "";
				da.GetFormula(eh, ref formula, ref select, ref where, ref condition);
				StringBuilder s = new StringBuilder(@"
INSERT INTO @MeasureTime
SELECT E.ElementId, LocationId, AgencyId, StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup,$PROGRAMID$ LookupId, 
($FORMULA$) CellValue, 
IsSystemEstimate, IsUserEstimate, 0 IsBlend
FROM (
SELECT $ELEMENTID$ ToElementId, LocationId, AgencyId, StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup,$PROGRAMID$ LookupId, 
Sum(IsSystemEstimate) as IsSystemEstimate, Sum(IsUserEstimate) as isUserEstimate,
$SELECT$
FROM @MeasureTime 
WHERE $ELEMENTID$ in 
(
select elementID
from TElementCalculation 
where calculationType='C' and CYMonthStart<=
case 
when len(timeId)=4
then  Timeid+'09' 
when len(timeId)=6 and Substring(timeID,5,1)='Q'
then case 
when SubString(timeID,6,1)='1'
then convert(varchar(6),convert(int,SubString(TimeID,1,4))-1)+'12' 
when SubString(timeID,6,1)='2'
then SubString(TimeID,1,4)+'03' 
when SubString(timeID,6,1)='3'
then SubString(TimeID,1,4)+'06' 
when SubString(timeID,6,1)='4'
then SubString(TimeID,1,4)+'09' 
end 
else TimeId 
end 
and CYMonthEnd>=
case 
when len(timeId)=4
then  Timeid+'09' 
when len(timeId)=6 and Substring(timeID,5,1)='Q'
then case 
when SubString(timeID,6,1)='1'
then convert(varchar(6),convert(int,SubString(TimeID,1,4))-1)+'12' 
when SubString(timeID,6,1)='2'
then SubString(TimeID,1,4)+'03' 
when SubString(timeID,6,1)='3'
then SubString(TimeID,1,4)+'06' 
when SubString(timeID,6,1)='4'
then SubString(TimeID,1,4)+'09' 
end 
else TimeId 
end 
) and ElementId IN ($WHERE$) 
GROUP BY LocationId, AgencyId, StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup,$PROGRAMID$ LookupId
) M 
INNER JOIN TElement E ON E.ElementId = M.ToElementId $CONDITION$
");
				s.Replace("$ELEMENTID$", eh.ToString());
				s.Replace("$FORMULA$", formula);
				s.Replace("$SELECT$", select);
				s.Replace("$WHERE$", where);
				// no condition
				s.Replace("$CONDITION$", "");

				sql.Append(s.ToString());
			}
			return sql.ToString();
		}


		//


		public string AggregateTime(){
			return AggregateTime(false);
		}

      /*
	   * We keep the source codes for this function in NDB. 
	   * In PIDB the lookupID is defined varchar(12). 
	   * In NDB  the lookupID is defined varchar(30) (new requirement)
	   * Commented by Szheng 
     */
		public string AggregateTime(bool isAccumulate){

			StringBuilder sql = new StringBuilder();

			if(isAccumulate){
				for(int i = 0; i<TimeArray.Count;i++)
					sql.Append(AggregateTimeInstance((Time) TimeArray[i]));
			}
			else{
				foreach (TimeLevelEnum t in Enum.GetValues(typeof(TimeLevelEnum))) 
					sql.Append(AggregateTimeInstance(t));
			}

			string temp = @"
DECLARE @MeasureTime table (
ElementId int NOT NULL, LocationId varchar(10) NOT NULL, AgencyId varchar(10) NULL, StateId smallint NULL, RegionId smallint NULL, 
TimeId varchar(6) NOT NULL, FiscalYear smallint NOT NULL, FiscalQuarter tinyint NULL, FiscalMonth tinyint NULL, 
ProgramGroupType char(1) NULL, ProgramGroup varchar(12) NULL, $PROGRAMIDDECLARE$ LookupId varchar(30) NULL, 
CellValue decimal(22,4) NULL, 
IsSystemEstimate tinyint NOT NULL, IsUserEstimate tinyint NOT NULL, IsBlend tinyint NOT NULL)
";

			string tempInsert = @"
INSERT INTO @MeasureTime
";

			return temp + ((sql.ToString().EndsWith(" UNION ")) ? (tempInsert + sql.Remove(sql.Length - 7, 7).ToString()) : "");
		}


		public string AggregateTimeInstance(TimeLevelEnum t){
			return AggregateTimeInstance(t, false, null);
		}

		public string AggregateTimeInstance(Time t){
			return AggregateTimeInstance(TimeLevelEnum.Month , true, t);
		}

		public string AggregateTimeInstance(TimeLevelEnum t,bool isAccumulate, Time timeId){
			
			//We need to modify something in here By Shanyu Zheng  
			if( isAccumulate)
				t = timeId.TimeLevel ;
			
			StringBuilder s = new StringBuilder("");
               // CR 2585
            if (t == TimeLevelEnum.Quarter || t == TimeLevelEnum.Year) {
                s.Append(@"
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, $FinalPROGRAMID$ M.LookupId, 
	CASE WHEN M.AggregateMethod = 'S10' THEN SUM(CASE M.IsS10 WHEN 0 THEN 0 ELSE M.CellValue END) 
	WHEN M.AggregateMethod = 'A9' THEN CASE when FiscalYear =2021 then SUM(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END)/9
                                            when FiscalYear =2022 then SUM(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END)/9
                                            else AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) END
	WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) $CSFPSql$ ELSE SUM(M.CellValue) END CellValue ,  
	CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
	CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
	CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
FROM @MeasureLocation M
WHERE M.AggregateMethod IN ('S', 'A', 'A9','ACS', 'S10') AND $TIMEWHERE$
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
");

                /* CR1780 for CSFP Calculation. Modified by Shanyu Zheng 10/18/2010 */

                StringBuilder strCSFPSql=new StringBuilder();
                if(isAccumulate==false)
                {
                    if(t == TimeLevelEnum.Year)
                    {
                        strCSFPSql.Append(@" When M.AggregateMethod='ACS' Then  
                                 Case  when FiscalYear<$CSFPYear$ then Sum(M.CellValue)/12
                                       when FiscalYear=$CSFPYear$ then Sum(M.CellValue)/$CSFPMonth$ 
                                       else  AVG(M.CellValue) End  ");
                        strCSFPSql.Replace("$CSFPYear$", CSFPYear.ToString());
                        strCSFPSql.Replace("$CSFPMonth$",CSFPMonth.ToString());
                    }
                    else if(t == TimeLevelEnum.Quarter)
                    {
                        strCSFPSql.Append(@" When M.AggregateMethod='ACS' Then  
                                 Case  when FiscalYear<$CSFPYear$ then Sum(M.CellValue)/3
                                       when FiscalYear=$CSFPYear$ and FiscalQuarter<$CSFPQuarter$ then Sum(M.CellValue)/3
                                       when FiscalYear=$CSFPYear$ and FiscalQuarter=$CSFPQuarter$ then 
                                            case when $CSFPQuarter$=1 then Sum(M.CellValue)/$CSFPMonth$
                                                 when $CSFPQuarter$=2 then Sum(M.CellValue)/($CSFPMonth$-3)
                                                 when $CSFPQuarter$=3 then Sum(M.CellValue)/($CSFPMonth$-6)
                                                 when $CSFPQuarter$=4 then Sum(M.CellValue)/($CSFPMonth$-9) 
                                                 else AVG(M.CellValue) End                                                  
                                       else  AVG(M.CellValue) End  ");

                        strCSFPSql.Replace("$CSFPYear$", CSFPYear.ToString());
                        strCSFPSql.Replace("$CSFPQuarter$", CSFPQuarter.ToString());
                        strCSFPSql.Replace("$CSFPMonth$",CSFPMonth.ToString());
                    }
                }
                else
                {
                    if((t==TimeLevelEnum.Year)||(t==TimeLevelEnum.Quarter))
                    {
                        strCSFPSql.Append(@" When M.AggregateMethod='ACS' Then  
                                 Case  when FiscalYear<$CSFPYear$ then Sum(M.CellValue)/12
                                       when FiscalYear=$CSFPYear$ then Sum(M.CellValue)/$CSFPMonth$ 
                                       else  AVG(M.CellValue) End  ");
                        strCSFPSql.Replace("$CSFPYear$", CSFPYear.ToString());
                        strCSFPSql.Replace("$CSFPMonth$",CSFPMonth.ToString());
                    }
                }


                s.Replace("$CSFPSql$",strCSFPSql.ToString());
                /* Modified by Francis Zhu on 10/16/2007 to add 'MB' AggregationMethod
					s.Append(@"
						UNION  
						SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
							M.ProgramGroupType, M.ProgramGroup, $MPROGRAMID$ M.LookupId, 
							M.CellValue, 
							M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend 
						FROM @MeasureLocation M
						INNER JOIN (
						SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
						FROM @MeasureLocation M
						WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD') AND $TIMEWHERE$
						GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.LookupId, M.FiscalYear
						) M2 ON M2.ElementId = M.ElementId AND M2.LocationId = M.LocationId AND M2.ProgramGroupType = M.ProgramGroupType AND M2.ProgramGroup = M.ProgramGroup AND M2.LookupId = M.LookupId AND M2.FiscalYear = M.FiscalYear 
						AND (M.FiscalMonth = CASE M.AggregateMethod WHEN 'BB' THEN M2.MinFiscalMonth ELSE M2.MaxFiscalMonth END)
						");
						*/
                //CER 1633 
                if(IsTotal&&t == TimeLevelEnum.Year)
                {
                    s.Append(@"
						UNION  
						SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
							M.ProgramGroupType, M.ProgramGroup, $FinalPROGRAMID$ M.LookupId, 
							M.CellValue, 
							M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend 
						FROM @MeasureLocation M
						INNER JOIN (
						SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.FiscalYear, null MinFiscalMonth, null MaxFiscalMonth 
						FROM @MeasureLocation M
						WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD','MB') AND $TIMEWHERE$
						GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.LookupId, M.FiscalYear
						) M2 ON M2.ElementId = M.ElementId AND M2.LocationId = M.LocationId AND M2.ProgramGroupType = M.ProgramGroupType AND M2.ProgramGroup = M.ProgramGroup AND M2.LookupId = M.LookupId AND M2.FiscalYear = M.FiscalYear 
						
						");
                }
                else if (IsSS3&&(t!=TimeLevelEnum.Quarter))
                {
                    s.Append(@"
						UNION  
						SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$  TimeId, $FISCALYEAR$                                      FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
							   M.ProgramGroupType, M.ProgramGroup, $FinalPROGRAMID$ M.LookupId, 
							   M.CellValue, 
							   M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend From 
						(SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$  TimeId, $FISCALYEAR$                                      FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth,
							    M.ProgramGroupType, M.ProgramGroup, $MPROGRAMID$ M.LookupId, M.CellValue, 
							    M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend 
						FROM @MeasureLocation M, 
						(select Elementid,LocationId, AgencyId, StateId, RegionId, CAST(FiscalYear AS varchar(4)) TimeId, 
						 max(FiscalMonth) FiscalMonth, ProgramGroupType, ProgramGroup, $MPROGRAMID$ LookupId, IsSystemEstimate,                            IsUserEstimate, IsBlend 
						FROM @MeasureLocation M group by ElementId, ProgramGroupType, 
						ProgramGroup,$MPROGRAMID$  RegionId, StateId, AgencyId,LookupId, FiscalYear,
						LocationId, IsSystemEstimate, IsUserEstimate, IsBlend
						) T 
						where M.Elementid = T.Elementid and M.FiscalMonth = T.FiscalMonth and isnull(M.AgencyId, -1) = isnull(T.AgencyId, -1)
						and M.ProgramGroupType=T.ProgramGroupType and M.ProgramGroup = T.ProgramGroup and isnull(M.RegionId, 99) = isnull(T.RegionId, 99) and
						isnull(M.StateId, -1) = isnull(T.StateId, -1) and M.LookupId = T.LookupId and M.LocationId = T.LocationId
						and M.IsSystemEstimate = T.IsSystemEstimate and M.IsUserEstimate = T.IsUserEstimate and M.Isblend = T.IsBlend
						) M

						INNER JOIN (
						SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
						FROM @MeasureLocation M
						WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD','MB') AND $TIMEWHERE$
						GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.LookupId, M.FiscalYear
						) M2 ON M2.ElementId = M.ElementId AND M2.LocationId = M.LocationId AND M2.ProgramGroupType = M.ProgramGroupType AND M2.ProgramGroup = M.ProgramGroup AND M2.LookupId = M.LookupId AND M2.FiscalYear = M.FiscalYear 
						
						");
                }
                else
                {
                    s.Append(@"
						UNION  
						SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
							M.ProgramGroupType, M.ProgramGroup, $FinalPROGRAMID$ M.LookupId, 
							M.CellValue, 
							M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend 
						FROM @MeasureLocation M
						INNER JOIN (
						SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
						FROM @MeasureLocation M
						WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD','MB') AND $TIMEWHERE$
						GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.LookupId, M.FiscalYear
						) M2 ON M2.ElementId = M.ElementId AND M2.LocationId = M.LocationId AND M2.ProgramGroupType = M.ProgramGroupType AND M2.ProgramGroup = M.ProgramGroup AND M2.LookupId = M.LookupId AND M2.FiscalYear = M.FiscalYear 
						AND $MMFM$
						");
                    //CR 2186 and 2243; fix SS6 FY column for PTD elements; fix SS1 to have 'EB' similar as 'PTD' to show latest value in the last column for FY, such change also fix the US FY total for other reports for 'EB' elements only
                    if (this.Location != "0" && IsSC4 && IsSC5 || this.Location == "0" && !IsSC4 || IsSS6)                                 
                        s.Replace("$MMFM$", "(M.FiscalMonth = CASE M.AggregateMethod WHEN 'BB' THEN M2.MinFiscalMonth ELSE M2.MaxFiscalMonth END)");
                    else
                        //s.Replace("$MMFM$", "(M.FiscalMonth = CASE M.AggregateMethod WHEN 'BB' THEN M2.MinFiscalMonth WHEN 'EB' THEN M2.MaxFiscalMonth WHEN 'MB' THEN M2.MaxFiscalMonth ELSE M.FiscalMonth END) ");
                        s.Replace("$MMFM$", "(M.FiscalMonth = CASE M.AggregateMethod WHEN 'BB' THEN M2.MinFiscalMonth WHEN 'MB' THEN M2.MaxFiscalMonth ELSE M.FiscalMonth END) ");

                }
            }
				else{ // monthly does not need aggreation, A9 for June will get 0 cellvalue
				/* Modified by Francis Zhu on 10/16/2007 to add 'MB' AggregationMethod
				s.Append(@"
						SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
							M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LookupId, 
							SUM(M.CellValue) CellValue,  
							CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
							CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
							CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
						FROM @MeasureLocation M 
						WHERE M.AggregateMethod IN ('S', 'A', 'A9', 'S10', 'BB', 'EB') AND $TIMEWHERE$
						GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
						");
				*/
				if(isAccumulate==false)
				{
					s.Append(@"
						SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
							M.ProgramGroupType, M.ProgramGroup,$FinalPROGRAMID$ M.LookupId, 
							SUM(M.CellValue) CellValue,  
							CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
							CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
							CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
						FROM @MeasureLocation M 
						WHERE M.AggregateMethod IN ('S', 'A', 'A9','ACS', 'S10', 'BB', 'EB', 'PTD','MB') AND $TIMEWHERE$
						GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
						");
				}
				else 
				{
					s.Append(@"
						SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
							M.ProgramGroupType, M.ProgramGroup,$FinalPROGRAMID$ M.LookupId, 
                            Case When M.AggregateMethod='ACS' Then  
                                 Case  when FiscalYear<$CSFPYear$ then Sum(M.CellValue)/12
                                       when FiscalYear=$CSFPYear$ then Sum(M.CellValue)/$CSFPMonth$ 
                                       else  AVG(M.CellValue) End
							else SUM(M.CellValue) End CellValue,  
							CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
							CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
							CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
						FROM @MeasureLocation M 
						WHERE M.AggregateMethod IN ('S', 'A', 'A9','ACS', 'S10', 'BB', 'EB', 'PTD','MB') AND $TIMEWHERE$
						GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,$MPROGRAMID$ M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
						");
						  
					s.Replace("$CSFPYear$", CSFPYear.ToString());
					s.Replace("$CSFPMonth$",CSFPMonth.ToString());
				}
			}

			bool hasTime = false;
			s.Replace("$FISCALYEAR$", "M.FiscalYear");
			switch (t) {
				case TimeLevelEnum.Year :
					if (hasYear) {
						hasTime = true;
						if (isAccumulate){
							s.Replace("$TIMEWHERE$", "FiscalYear = " + timeId.FiscalYear.ToString() + " " );
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4))");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear");

						}else{
							s.Replace("$TIMEWHERE$", timeYearString);
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4))");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear");
						}
						s.Replace("$FISCALQUARTER$", "NULL");
						s.Replace("$FISCALMONTH$", "NULL");
					}
					break;
				case TimeLevelEnum.Quarter :
					if (hasQuarter) {
						hasTime = true;
						if (isAccumulate){
							s.Replace("$TIMEWHERE$", "(FiscalYear = " + timeId.FiscalYear.ToString() + " AND FiscalQuarter <= " + timeId.FiscalQuarter.ToString() + ") ");
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4)) + 'Q" + timeId.FiscalQuarter.ToString() + "' ");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear");
							s.Replace("$FISCALQUARTER$",timeId.FiscalQuarter.ToString() );
							s.Replace("$FISCALMONTH$", "NULL");

						}else{
							s.Replace("$TIMEWHERE$", timeQuarterString);
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4)) + 'Q' + CAST(M.FiscalQuarter AS varchar(1))");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter");
						}

						s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
						s.Replace("$FISCALMONTH$", "NULL");
					}
					break;
				case TimeLevelEnum.Month :
					if (hasMonth) {
						hasTime = true;
					if (isAccumulate){
						s.Replace("$TIMEWHERE$", "(FiscalYear = " + timeId.FiscalYear.ToString() + " AND FiscalMonth <= " + timeId.FiscalMonth.ToString() + ") ");
						s.Replace("$TIMEID$", "'" + timeId.CYMonth.ToString() + "'");
						s.Replace("$AGGREGATETIME$", "M.FiscalYear");
						s.Replace("$FISCALQUARTER$", timeId.FiscalQuarter.ToString());
						s.Replace("$FISCALMONTH$", timeId.FiscalMonth.ToString() );
					}else{
						s.Replace("$TIMEWHERE$", timeMonthString);
						s.Replace("$TIMEID$", "CAST(M.CYMonth AS varchar(6))");
						s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth");
					}
						s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
						s.Replace("$FISCALMONTH$", "M.FiscalMonth");
					}
					break;
			}
			
			if (hasTime)
					return s.ToString() + " UNION ";
			else
					return "";
		}


		/*public string AggregateTime1() {
			StringBuilder sql = new StringBuilder();

			foreach (TimeLevelEnum t in Enum.GetValues(typeof(TimeLevelEnum))) {
				StringBuilder s = new StringBuilder("");
				if (t == TimeLevelEnum.Quarter || t == TimeLevelEnum.Year) {
					s.Append(@"
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	CASE WHEN M.AggregateMethod = 'S10' THEN SUM(CASE M.IsS10 WHEN 0 THEN 0 ELSE M.CellValue END) 
	WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) ELSE SUM(M.CellValue) END CellValue,  
	CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
	CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
	CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
FROM @MeasureLocation M
WHERE M.AggregateMethod IN ('S', 'A', 'A9', 'S10') AND $TIMEWHERE$
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
");
					s.Append(@"
UNION  
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	M.CellValue, 
	M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend 
FROM @MeasureLocation M
INNER JOIN (
SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
FROM @MeasureLocation M
WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD') AND $TIMEWHERE$
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup, M.LocationId, M.LookupId, M.FiscalYear
) M2 ON M2.ElementId = M.ElementId AND M2.LocationId = M.LocationId AND M2.ProgramGroupType = M.ProgramGroupType AND M2.ProgramGroup = M.ProgramGroup AND M2.LookupId = M.LookupId AND M2.FiscalYear = M.FiscalYear 
AND (M.FiscalMonth = CASE M.AggregateMethod WHEN 'BB' THEN M2.MinFiscalMonth ELSE M2.MaxFiscalMonth END)
");
				}
				else{ // monthly does not need aggreation, A9 for June will get 0 cellvalue
					s.Append(@"
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	SUM(M.CellValue) CellValue,  
	CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
	CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
	CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
FROM @MeasureLocation M
WHERE M.AggregateMethod IN ('S', 'A', 'A9', 'S10') AND $TIMEWHERE$
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
");
				}

				bool hasTime = false;
				s.Replace("$FISCALYEAR$", "M.FiscalYear");
				switch (t) {
					case TimeLevelEnum.Year :
						if (hasYear) {
							hasTime = true;
							s.Replace("$TIMEWHERE$", timeYearString);
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4))");
							s.Replace("$FISCALQUARTER$", "NULL");
							s.Replace("$FISCALMONTH$", "NULL");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear");
						}
						break;
					case TimeLevelEnum.Quarter :
						if (hasQuarter) {
							hasTime = true;
							s.Replace("$TIMEWHERE$", timeQuarterString);
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4)) + 'Q' + CAST(M.FiscalQuarter AS varchar(1))");
							s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
							s.Replace("$FISCALMONTH$", "NULL");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter");
						}
						break;
					case TimeLevelEnum.Month :
						if (hasMonth) {
							hasTime = true;
							s.Replace("$TIMEWHERE$", timeMonthString);
							s.Replace("$TIMEID$", "CAST(M.CYMonth AS varchar(6))");
							s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
							s.Replace("$FISCALMONTH$", "M.FiscalMonth");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth");
						}
						break;
				}
				if (hasTime)
					sql.Append(s + " UNION ");

			}
			string temp = @"
DECLARE @MeasureTime table (
ElementId int NOT NULL, LocationId varchar(10) NOT NULL, AgencyId varchar(10) NULL, StateId smallint NULL, RegionId smallint NULL, 
TimeId varchar(6) NOT NULL, FiscalYear smallint NOT NULL, FiscalQuarter tinyint NULL, FiscalMonth tinyint NULL, 
ProgramGroupType char(1) NULL, ProgramGroup varchar(12) NULL, LookupId varchar(12) NULL, 
CellValue decimal(22,4) NULL, 
IsSystemEstimate tinyint NOT NULL, IsUserEstimate tinyint NOT NULL, IsBlend tinyint NOT NULL)
";

			string tempInsert = @"
INSERT INTO @MeasureTime
";

			return temp + ((sql.ToString().EndsWith(" UNION ")) ? (tempInsert + sql.Remove(sql.Length - 7, 7).ToString()) : "");
		}
*/
		/*private string accumulate_AggregateTime(){
			StringBuilder sql = new StringBuilder();

			foreach (TimeLevelEnum t in Enum.GetValues(typeof(TimeLevelEnum))) {
				StringBuilder s = new StringBuilder("");
				if (t == TimeLevelEnum.Quarter || t == TimeLevelEnum.Year) {
					s.Append(@"
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	CASE WHEN M.AggregateMethod = 'S10' THEN SUM(CASE M.IsS10 WHEN 0 THEN 0 ELSE M.CellValue END) 
	WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) ELSE SUM(M.CellValue) END CellValue,  
	CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
	CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
	CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
FROM @MeasureLocation M
WHERE M.AggregateMethod IN ('S', 'A', 'A9', 'S10') AND $TIMEWHERE$
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
");
					s.Append(@"
UNION  
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	M.CellValue, 
	M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend 
FROM @MeasureLocation M
INNER JOIN (
SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
FROM @MeasureLocation M
WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD') AND $TIMEWHERE$
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup, M.LocationId, M.LookupId, M.FiscalYear
) M2 ON M2.ElementId = M.ElementId AND M2.LocationId = M.LocationId AND M2.ProgramGroupType = M.ProgramGroupType AND M2.ProgramGroup = M.ProgramGroup AND M2.LookupId = M.LookupId AND M2.FiscalYear = M.FiscalYear 
AND (M.FiscalMonth = CASE M.AggregateMethod WHEN 'BB' THEN M2.MinFiscalMonth ELSE M2.MaxFiscalMonth END)
");
				}
				else{ // monthly does not need aggreation, A9 for June will get 0 cellvalue
					s.Append(@"
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	SUM(M.CellValue) CellValue,  
	CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
	CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
	CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend
FROM @MeasureLocation M
WHERE M.AggregateMethod IN ('S', 'A', 'A9', 'S10') AND $TIMEWHERE$
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
");
				}

				bool hasTime = false;
				s.Replace("$FISCALYEAR$", "M.FiscalYear");
				switch (t) {
					case TimeLevelEnum.Year :
						if (hasYear) {
							hasTime = true;
							s.Replace("$TIMEWHERE$", timeYearString);
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4))");
							s.Replace("$FISCALQUARTER$", "NULL");
							s.Replace("$FISCALMONTH$", "NULL");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear");
						}
						break;
					case TimeLevelEnum.Quarter :
						if (hasQuarter) {
							hasTime = true;
							s.Replace("$TIMEWHERE$", timeQuarterString);
							s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4)) + 'Q' + CAST(M.FiscalQuarter AS varchar(1))");
							s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
							s.Replace("$FISCALMONTH$", "NULL");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter");
						}
						break;
					case TimeLevelEnum.Month :
						if (hasMonth) {
							hasTime = true;
							s.Replace("$TIMEWHERE$", timeMonthString);
							s.Replace("$TIMEID$", "CAST(M.CYMonth AS varchar(6))");
							s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
							s.Replace("$FISCALMONTH$", "M.FiscalMonth");
							s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth");
						}
						break;
				}
				if (hasTime)
					sql.Append(s + " UNION ");

			}
			string temp = @"
DECLARE @MeasureTime table (
ElementId int NOT NULL, LocationId varchar(10) NOT NULL, AgencyId varchar(10) NULL, StateId smallint NULL, RegionId smallint NULL, 
TimeId varchar(6) NOT NULL, FiscalYear smallint NOT NULL, FiscalQuarter tinyint NULL, FiscalMonth tinyint NULL, 
ProgramGroupType char(1) NULL, ProgramGroup varchar(12) NULL, LookupId varchar(12) NULL, 
CellValue decimal(22,4) NULL, 
IsSystemEstimate tinyint NOT NULL, IsUserEstimate tinyint NOT NULL, IsBlend tinyint NOT NULL)
";

			string tempInsert = @"
INSERT INTO @MeasureTime
";

			return temp + ((sql.ToString().EndsWith(" UNION ")) ? (tempInsert + sql.Remove(sql.Length - 7, 7).ToString()) : "");
		}
*/


		public string AggregateLocation(){
			return AggregateLocation(false);
		}

		/*
		 * We still keep the source code for AggregateLocation in NDB
		 * In PIDB the lookupID is defined varchar(12)
		 * In NDB the lookupID is defined varchar(30)
		 * Commented by SZheng 
		 */
		public string AggregateLocation(bool isForSSReport) {
			StringBuilder sql = new StringBuilder();

			foreach (TimeLevelEnum t in Enum.GetValues(typeof(TimeLevelEnum))) {
				foreach (LocationLevelEnum l in Enum.GetValues(typeof(LocationLevelEnum))) {
					IList listPartition = partitionArray.GetKeyList();
					IList listElement = partitionArray.GetValueList();
					for (int par=0; par < listPartition.Count; par++) {

						ElementPartition ep = (ElementPartition)listElement[par];

						StringBuilder s = new StringBuilder(@"
SELECT M.ElementId, $LOCATIONID$ LocationId, $AGENCYID$ AgencyId, $STATEID$ StateId, $REGIONID$ RegionId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
	E.ProgramGroupType, E.ProgramGroup, $PPROGRAMID$ M.LookupId, 
	SUM(M.CellValue) CellValue, 
	CASE WHEN SUM(CONVERT(int,M.IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
	CASE WHEN SUM(CONVERT(int,M.IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
	CASE WHEN SUM(CONVERT(int,M.IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend, 
	M.AggregateMethod, IsS10, IsA9
FROM $SC4$ 
$SQLDATABASE$TMeasure$PARTITIONNAME$ M
$SS3$
INNER JOIN TProgram P ON P.ProgramId = M.ProgramId

INNER JOIN FSplitElement('$ELEMENTPROGRAMLIST$') E ON M.ElementId = E.ElementId AND (
	((E.ProgramGroupType = 'M' AND E.ProgramGroup = P.MainProgramId) OR (E.ProgramGroupType IS NULL AND E.ProgramGroup IS NULL) OR (E.ProgramGroupType = '' AND E.ProgramGroup = '')) OR
	(E.ProgramGroupType = 'B' AND E.ProgramGroup = P.BenefitId) OR
	(E.ProgramGroupType = 'S' AND E.ProgramGroup = P.ProgramId) OR
	(E.ProgramGroupType = 'C' AND E.ProgramGroup = M.LookupId)
	
	) 
WHERE M.ElementId IN ($ELEMENTLIST$) $LOCATIONWHERE$ AND $TIMEWHERE$
AND ((M.CYMonth <= $CYMONTHEND$ AND E.Is366A = 0) OR (M.CYMonth <= $CYMONTHEND366A$ AND E.Is366A = 1))
$SC4A$ 
GROUP BY M.ElementId, E.ProgramGroupType, E.ProgramGroup,$PPROGRAMID$  $AGGREGATELOCATION$ M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.LookupId, M.AggregateMethod, IsS10, IsA9
");
						//CER 1633 
//						if(IsSS3)
//							s.Replace("$SS3$", "INNER JOIN (Select distinct AgencyId, Max(Cymonth) Cymonth from $SQLDATABASE$TMeasure$PARTITIONNAME$ where Elementid = $ELEMENTLIST$ $LOCATIONWHERE$ AND $TIMEWHERE$ Group by AgencyId ) NN ON M.AGENCYID = NN.AGENCYID AND M.CYMONTH=NN.CYMONTH");
//						else
							s.Replace("$SS3$","");

						s.Replace("$SQLDATABASE$", SqlDatabase + ".dbo.");
						s.Replace("$PARTITIONNAME$", (String)listPartition[par]);
                        string sc = (String)listPartition[par]; //CR 2186
						s.Replace("$ELEMENTLIST$", ep.ElementString);
                        string epes = ep.ElementString; //CR 2186
						s.Replace("$ELEMENTPROGRAMLIST$", ep.ElementProgramString);
						if (cutoffCYMonth == 0) {
							s.Replace("$CYMONTHEND$", ndbDatabase.CYMonthEnd.ToString());
							s.Replace("$CYMONTHEND366A$", ndbDatabase.CYMonthEnd366A.ToString());
						} else {
							s.Replace("$CYMONTHEND$", cutoffCYMonth.ToString());
							s.Replace("$CYMONTHEND366A$", cutoffCYMonth.ToString());
						}

						bool hasLocation = false;
						if ( isForSSReport == true){
							s.Replace("$REGIONID$", "M.RegionId");
							s.Replace("$STATEID$", "M.StateId");
							s.Replace("$AGENCYID$", "M.AgencyId");
							s.Replace("$AGGREGATELOCATION$", "M.RegionId, M.StateId, M.AgencyId,");
						}
						switch (l) {
							case LocationLevelEnum.US :
								if (hasUS) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "");
									s.Replace("$LOCATIONID$", "'0'");
									s.Replace("$REGIONID$", "NULL");
									s.Replace("$STATEID$", "NULL");
									s.Replace("$AGENCYID$", "NULL");
									s.Replace("$AGGREGATELOCATION$", "");
                                    //CR 2186 // fix SS1 to have 'EB' similar as 'PTD' to show latest value in the last column for FY, such change also fix the US FY total for other reports for 'EB' elements only
                                    if ((t == TimeLevelEnum.Year && IsSC4) || (t == TimeLevelEnum.Quarter && IsSC4 && !IsMQ))
                                    {
                                        s.Replace("$SC4$", "(" + "Select M1.ElementId, M1.AgencyId, M1.FiscalYear, CASE WHEN (M1.AggregateMethod in ('PTD','EB')) THEN MAX(M1.CYMonth) ELSE NULL END MAXCYMonth FROM " +
                                        SqlDatabase + ".dbo." + "TMeasure" + sc + " M1 WHERE M1.ElementId IN (" + epes + ") and " + "$M1Time$" + 
                                        " GROUP BY M1.AggregateMethod,M1.ElementId, M1.FiscalYear, M1.AgencyId" + ")" + " U,");
                                        s.Replace("$SC4A$", "And M.CYMONTH = CASE WHEN (M.AggregateMethod in ('PTD','EB')) THEN U.MAXCYMONTH ELSE M.CYMONTH END AND M.AgencyId=U.AgencyId and M.ElementId=U.ElementId AND M.FiscalYear=U.FiscalYear ");
                                    }
                                    else
                                    {
                                        s.Replace("$SC4$", "");
                                        s.Replace("$SC4A$", "");
                                    }
								}
								break;
							case LocationLevelEnum.Region :
								if (hasRegion) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "AND " + locationRegionString);
									s.Replace("$LOCATIONID$", "CAST(M.RegionId AS varchar(10))");
									s.Replace("$REGIONID$", "M.RegionId");
									s.Replace("$STATEID$", "NULL");
									s.Replace("$AGENCYID$", "NULL");
									s.Replace("$AGGREGATELOCATION$", "M.RegionId,");
                                    //CR 2243  //fix SS1 to have 'EB' similar as 'PTD' to show latest value in the last column for FY, such change also fix the US FY total for other reports for 'EB' elements only
                                    if (((t == TimeLevelEnum.Year) && (!IsSC5 || IsSS1)) || ((t == TimeLevelEnum.Quarter) && (!IsSC5 || IsSS1) && !IsMQ))
                                    {
                                        s.Replace("$SC4$", "(" + "Select M1.ElementId, M1.AgencyId, M1.FiscalYear, CASE WHEN (M1.AggregateMethod in ('PTD','EB')) THEN MAX(M1.CYMonth) ELSE NULL END MAXCYMonth FROM " +
                                        SqlDatabase + ".dbo." + "TMeasure" + sc + " M1 WHERE M1.ElementId IN (" + epes + ") and " + "$M1Time$" + " and M1." + locationRegionString + 
                                        " GROUP BY M1.AggregateMethod, M1.ElementId, M1.FiscalYear, M1.AgencyId" + ")" + " U,");
                                        s.Replace("$SC4A$", "And M.CYMONTH = CASE WHEN (M.AggregateMethod in ('PTD','EB')) THEN U.MAXCYMONTH ELSE M.CYMONTH END AND M.AgencyId=U.AgencyId and M.ElementId=U.ElementId AND M.FiscalYear=U.FiscalYear ");
                                    }
                                    else
                                    {
                                        s.Replace("$SC4$", "");
                                        s.Replace("$SC4A$", "");
                                    }
                                }
								break;
							case LocationLevelEnum.State :
								if (hasState) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "AND " + locationStateString);
									s.Replace("$LOCATIONID$", "CAST(M.StateId AS varchar(10))");
									s.Replace("$REGIONID$", "M.RegionId");

									s.Replace("$STATEID$", "M.StateId");
									s.Replace("$AGENCYID$", "NULL");
									s.Replace("$AGGREGATELOCATION$", "M.RegionId, M.StateId,");
                                    //CR 2243 //fix SS1 to have 'EB' similar as 'PTD' to show latest value in the last column for FY, such change also fix the US FY total for other reports for 'EB' elements only
                                    if (((t == TimeLevelEnum.Year) && (!IsSC5 || IsSS1)) || ((t == TimeLevelEnum.Quarter) && (!IsSC5 || IsSS1) && !IsMQ))
                                    {
                                        s.Replace("$SC4$", "(" + "Select M1.ElementId, M1.AgencyId, M1.FiscalYear, CASE WHEN (M1.AggregateMethod in ('PTD','EB')) THEN MAX(M1.CYMonth) ELSE NULL END MAXCYMonth FROM " +
                                        SqlDatabase + ".dbo." + "TMeasure" + sc + " M1 WHERE M1.ElementId IN (" + epes + ") and " + "$M1Time$" + " and M1." + locationStateString +
                                        " GROUP BY M1.AggregateMethod, M1.ElementId, M1.FiscalYear, M1.AgencyId" + ")" + " U,");
                                        s.Replace("$SC4A$", "And M.CYMONTH = CASE WHEN (M.AggregateMethod in ('PTD','EB')) THEN U.MAXCYMONTH ELSE M.CYMONTH END AND M.AgencyId=U.AgencyId and M.ElementId=U.ElementId AND M.FiscalYear=U.FiscalYear ");
                                    }
                                    else
                                    {
                                        s.Replace("$SC4$", "");
                                        s.Replace("$SC4A$", "");
                                    }
								}
								break;
							case LocationLevelEnum.Agency :
								if (hasAgency) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "AND " + locationAgencyString);
									s.Replace("$LOCATIONID$", "CAST(M.AgencyId AS varchar(10))");
									s.Replace("$REGIONID$", "M.RegionId");
									s.Replace("$STATEID$", "M.StateId");
									s.Replace("$AGENCYID$", "M.AgencyId");
									s.Replace("$AGGREGATELOCATION$", "M.RegionId, M.StateId, M.AgencyId,");
                                    s.Replace("$SC4$", "");     //CR 2186
                                    s.Replace("$SC4A$", "");    //CR 2186
								}
								break;
						}
					

						bool hasTime = false;
						s.Replace("$FISCALYEAR$", "M.FiscalYear");
                       
						switch (t) {
							case TimeLevelEnum.Year :
								if (hasYear) {
									hasTime = true;
									s.Replace("$TIMEWHERE$", "M." + timeYearString);
                                    string tqs = timeYearString.Replace("M", "M1"); //CR 2186
                                    s.Replace("$M1Time$", tqs + "and M1.CYMONTH<=" + ndbDatabase.CYMonthEnd.ToString());                     //CR 2230
								}
								break;
							case TimeLevelEnum.Quarter :
								if (hasQuarter) {
									hasTime = true;
									s.Replace("$TIMEWHERE$", timeQuarterString);
                                    string tqs = timeQuarterString.Replace("M", "M1");   //CR 2186
                                    s.Replace("$M1Time$", tqs);                          //CR 2186   
								}
								break;
							case TimeLevelEnum.Month :
								if (hasMonth) {
									hasTime = true;
									s.Replace("$TIMEWHERE$", timeMonthString);
                                    string tqs = timeMonthString.Replace("M", "M1");    //CR 2186
                                    s.Replace("$M1Time$", tqs);                         //CR 2186
								}
								break;
						}
						if (hasTime && hasLocation)
							sql.Append(s + " UNION ");

					}
				}
			}

			StringBuilder temp = new StringBuilder  (@"
DECLARE @MeasureLocation table (
ElementId int NOT NULL, LocationId varchar(10) NOT NULL, AgencyId varchar(10) NULL, StateId smallint NULL, RegionId smallint NULL, 
FiscalYear smallint NOT NULL, FiscalQuarter tinyint NULL, FiscalMonth tinyint NULL, CYMonth int NOT NULL, 
ProgramGroupType char(1) NULL, ProgramGroup varchar(12) NULL,$PROGRAMIDDECLARE$  LookupId varchar(30) NULL, 
CellValue decimal(22,4) NULL, 
IsSystemEstimate tinyint NOT NULL, IsUserEstimate tinyint NOT NULL, IsBlend tinyint NOT NULL, 
AggregateMethod varchar(3) NULL, IsS10 bit NOT NULL, IsA9 bit NOT NULL)
INSERT INTO @MeasureLocation
");

			return (sql.Length > 7) ? (temp + sql.Remove(sql.Length - 7, 7).ToString()) : "";
		}

		public string Aggregate() {
			StringBuilder sql = new StringBuilder();

			foreach (TimeLevelEnum t in Enum.GetValues(typeof(TimeLevelEnum))) {
				foreach (LocationLevelEnum l in Enum.GetValues(typeof(LocationLevelEnum))) {
					IList listPartition = partitionArray.GetKeyList();
					IList listElement = partitionArray.GetValueList();
					for (int par=0; par < listPartition.Count; par++) {

						ElementPartition ep = (ElementPartition)listElement[par];

						StringBuilder s = new StringBuilder(@"
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	CASE WHEN M.AggregateMethod = 'S10' THEN SUM(CASE M.IsS10 WHEN 0 THEN 0 ELSE M.CellValue END) 
	WHEN M.AggregateMethod = 'A9' THEN CASE when FiscalYear =2021 then SUM(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END)/9
                                            when FiscalYear =2022 then SUM(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END)/9
                                            else AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) END
	WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) $CSFPSql$  ELSE SUM(M.CellValue) END CellValue ,  
	SUM(IsSystemEstimate) IsSystemEstimate, SUM(IsUserEstimate) IsUserEstimate, SUM(IsBlend) IsBlend
FROM (
SELECT M.ElementId, $LOCATIONID$ LocationId, $AGENCYID$ AgencyId, $STATEID$ StateId, $REGIONID$ RegionId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
	E.ProgramGroupType, E.ProgramGroup, M.LookupId, 
	CASE WHEN SUM(CONVERT(int,M.IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
	CASE WHEN SUM(CONVERT(int,M.IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
	CASE WHEN SUM(CONVERT(int,M.IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend, 
	SUM(M.CellValue) CellValue, 
	M.AggregateMethod, IsS10, IsA9
FROM $SQLDATABASE$TMeasure$PARTITIONNAME$ M
INNER JOIN TProgram P ON P.ProgramId = M.ProgramId
INNER JOIN FSplitElement('$ELEMENTPROGRAMLIST$') E ON M.ElementId = E.ElementId AND (
	((E.ProgramGroupType = 'M' AND E.ProgramGroup = P.MainProgramId) OR (E.ProgramGroupType IS NULL AND E.ProgramGroup IS NULL)) OR
	(E.ProgramGroupType = 'B' AND E.ProgramGroup = P.BenefitId) OR
	(E.ProgramGroupType = 'P' AND E.ProgramGroup = P.ProgramId)
	)
WHERE M.ElementId IN ($ELEMENTLIST$) $LOCATIONWHERE$ AND $TIMEWHERE$ AND M.AggregateMethod IN ('S', 'A', 'A9', 'ACS', 'S10')
GROUP BY M.ElementId, E.ProgramGroupType, E.ProgramGroup, $AGGREGATELOCATION$ M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.LookupId, M.AggregateMethod, IsS10, IsA9
) M
GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $AGGREGATETIME$, M.LookupId, M.AggregateMethod
");

						/*
						if (ep.HasPTDElement) {
							s.Append(@"
UNION ALL
SELECT M.ElementId, M.LocationId, M.AgencyId, M.StateId, M.RegionId, $TIMEID$ TimeId, $FISCALYEAR$ FiscalYear, $FISCALQUARTER$ FiscalQuarter, $FISCALMONTH$ FiscalMonth, 
	M.ProgramGroupType, M.ProgramGroup, M.LookupId, 
	M.CellValue, 
	M.IsSystemEstimate, M.IsUserEstimate, M.IsBlend 
FROM TMeasure$PARTITIONNAME$ M
INNER JOIN (
SELECT M.ElementId, M.AgencyId, M.ProgramId, M.LookupId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
FROM TMeasure$PARTITIONNAME$ M
WHERE ElementId IN ($ELEMENTLIST$) $LOCATIONWHERE$ AND $TIMEWHERE$ AND M.AggregateMethod IN ('BB', 'EB', 'PTD')
GROUP BY M.ElementId, M.AgencyId, M.ProgramId, M.LookupId, M.FiscalYear
) M2 ON M2.ElementId = M.ElementId AND M2.AgencyId = M.AgencyId AND M2.ProgramId = M.ProgramId AND M2.LookupId = M.LookupId AND M2.FiscalYear = M.FiscalYear 
AND (M.FiscalMonth = CASE M.AggregateMethod WHEN 'BB' THEN M2.MinFiscalMonth ELSE M2.MaxFiscalMonth END)
) M
GROUP BY M.ElementId, $AGGREGATELOCATION$ M.TimeId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.ProgramId, M.LookupId
");
						}
						*/
						s.Replace("$SQLDATABASE$", SqlDatabase + ".dbo.");
						s.Replace("$PARTITIONNAME$", (String)listPartition[par]);
						s.Replace("$ELEMENTLIST$", ep.ElementString);
						s.Replace("$ELEMENTPROGRAMLIST$", ep.ElementProgramString);

						bool hasLocation = false;
						bool hasTime = false;
						switch (l) {
							case LocationLevelEnum.US :
								if (hasUS) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "");
									s.Replace("$LOCATIONID$", "'0'");
									s.Replace("$REGIONID$", "NULL");
									s.Replace("$STATEID$", "NULL");
									s.Replace("$AGENCYID$", "NULL");
									s.Replace("$AGGREGATELOCATION$", "");
								}
								break;
							case LocationLevelEnum.Region :
								if (hasRegion) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "AND " + locationRegionString);
									s.Replace("$LOCATIONID$", "CAST(M.RegionId AS varchar(10))");
									s.Replace("$REGIONID$", "M.RegionId");
									s.Replace("$STATEID$", "NULL");
									s.Replace("$AGENCYID$", "NULL");
									s.Replace("$AGGREGATELOCATION$", "M.RegionId,");
								}
								break;
							case LocationLevelEnum.State :
								if (hasState) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "AND " + locationStateString);
									s.Replace("$LOCATIONID$", "CAST(M.StateId AS varchar(10))");
									s.Replace("$REGIONID$", "M.RegionId");
									s.Replace("$STATEID$", "M.StateId");
									s.Replace("$AGENCYID$", "NULL");
									s.Replace("$AGGREGATELOCATION$", "M.RegionId, M.StateId,");
								}
								break;
							case LocationLevelEnum.Agency :
								if (hasAgency) {
									hasLocation = true;
									s.Replace("$LOCATIONWHERE$", "AND " + locationAgencyString);
									s.Replace("$LOCATIONID$", "CAST(M.AgencyId AS varchar(10))");
									s.Replace("$REGIONID$", "M.RegionId");
									s.Replace("$STATEID$", "M.StateId");
									s.Replace("$AGENCYID$", "M.AgencyId");
									s.Replace("$AGGREGATELOCATION$", "M.RegionId, M.StateId, M.AgencyId,");
								}
								break;
						}

						s.Replace("$FISCALYEAR$", "M.FiscalYear");
						switch (t) {
							case TimeLevelEnum.Year :
								if (hasYear) {
									hasTime = true;
									s.Replace("$TIMEWHERE$", timeYearString);
									s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4))");
									s.Replace("$FISCALQUARTER$", "NULL");
									s.Replace("$FISCALMONTH$", "NULL");
									s.Replace("$AGGREGATETIME$", "M.FiscalYear");
								}
								break;
							case TimeLevelEnum.Quarter :
								if (hasQuarter) {
									hasTime = true;
									s.Replace("$TIMEWHERE$", timeQuarterString);
									s.Replace("$TIMEID$", "CAST(M.FiscalYear AS varchar(4)) + 'Q' + CAST(M.FiscalQuarter AS varchar(1))");
									s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
									s.Replace("$FISCALMONTH$", "NULL");
									s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter");
								}
								break;
							case TimeLevelEnum.Month :
								if (hasMonth) {
									hasTime = true;
									s.Replace("$TIMEWHERE$", timeMonthString);
									s.Replace("$TIMEID$", "CAST(M.CYMonth AS varchar(6))");
									s.Replace("$FISCALQUARTER$", "M.FiscalQuarter");
									s.Replace("$FISCALMONTH$", "M.FiscalMonth");
									s.Replace("$AGGREGATETIME$", "M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth");
								}
								break;
						}
						if (hasTime && hasLocation)
							sql.Append(s + " UNION ALL ");

					}
				}
			}
			return sql.Remove(sql.Length - 11, 11).ToString();
		}

		public int GetNdbCutOffTime(string databaseName) 
		{
			int cutOffTime =0;
			string sql = @"
				SELECT CYMonthEnd FROM TNdbDatabase WHERE NdbDatabaseId = @DatabaseName
			";
			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@DatabaseName", SqlDbType.VarChar,100)		};
			parms[0].Value = databaseName;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms)) 
			{
				if (reader.Read()) 
				{
					cutOffTime = Int32.Parse(reader["CYMonthEnd"].ToString());
				}
				reader.Close();
			}
			return cutOffTime;
		}

		public void GetCSFPCutoff(int CSFPCutoffMonth)
		{

		   CSFPMonth=CSFPCutoffMonth % 100;		   
		   CSFPYear=CSFPCutoffMonth/100+((CSFPMonth > 9) ? 1 : 0);
			if(CSFPMonth>9) 
			{
				CSFPMonth=(CSFPMonth+1)%10;
			}
			else 
			{
              CSFPMonth=CSFPMonth+3;
			}
			if(CSFPMonth>=1 && CSFPMonth <=3)
			{
				CSFPQuarter=1;
			}
			else if(CSFPMonth>=4 && CSFPMonth<=6)
			{
				CSFPQuarter=2;
			}
			else if (CSFPMonth>=7 && CSFPMonth<=9)
			{
                 CSFPQuarter=3;
			}
			else if (CSFPMonth>=10 && CSFPMonth<=12)
			{
				CSFPQuarter=4;
			}

		}
		

	}

	public class ElementPartition {
		
		private string partitionName, elementString, elementProgramString, elementMainProgramString, elementBenefitString, elementSubProgramString;
		//private bool hasPTDElement;

		public ElementPartition() {}
		public ElementPartition(string partitionName, string elementString, string elementProgramString, string elementMainProgramString, string elementBenefitString, string elementSubProgramString) {
			this.PartitionName = partitionName;
			this.ElementString = elementString;
			this.ElementProgramString = elementProgramString;
			this.ElementMainProgramString = elementMainProgramString;
			this.ElementBenefitString = elementBenefitString;
			this.ElementSubProgramString = elementSubProgramString;
		}
		public string PartitionName {
			get {return partitionName;}
			set {partitionName = value;}
		}
		public string ElementString {
			get {return elementString;}
			set {
				elementString = value;
				//hasPTDElement = da.HasPTDElement(this.ElementString);
			}
		}
		public string ElementProgramString {
			get {return elementProgramString;}
			set {elementProgramString = value;}
		}
		public string ElementMainProgramString {
			get {return elementMainProgramString;}
			set {elementMainProgramString = value;}
		}
		public string ElementBenefitString {
			get {return elementBenefitString;}
			set {elementBenefitString = value;}
		}
		public string ElementSubProgramString {
			get {return elementSubProgramString;}
			set {elementSubProgramString = value;}
		}
		//public bool HasPTDElement {
		//get {return hasPTDElement;}
		//}

	}



	public class  Element {

		private long elementId;
		private string programGroupType;
		private string programGroup;
		//private bool isHighLevel;
		private string calculationLevel;

		public Element() {
		}

		public Element(long elementId) {
			this.elementId = elementId;
			this.programGroupType = "";
			this.programGroup = "";
		}

		public Element(long elementId, string programGroupType, string programGroup) {
			this.elementId = elementId;
			this.programGroupType = programGroupType;
			this.programGroup = programGroup;
			//this.isHighLevel = false;
			this.calculationLevel = NdbConstant.CalculationLow;
		}

		public Element(long elementId, string programGroupType, string programGroup, string calculation) {
			this.elementId = elementId;
			this.ProgramGroupType = programGroupType;
			this.programGroup = programGroup;
			//this.isHighLevel = (calculation.ToUpper() == NdbConstant.CalculationHigh);
			this.calculationLevel = calculation.ToUpper();
		}

		public long ElementId {
			get {return elementId;}
			set {elementId = value;}
		}

		public string ProgramGroupType {
			get {return programGroupType;}
			set {programGroupType = value;}
		}

		public string ProgramGroup {
			get {return programGroup;}
			set {programGroup = value;}
		}

		//public bool IsHighLevel {
		//get {return isHighLevel;}
		//set {isHighLevel = value;}
		//}
		public string CalculationLevel {
			get {return calculationLevel;}
			set {calculationLevel = value;}
		}

		public string PartitionName {
			get {
				long partition = (elementId / 1000);
				return partition.ToString("000");
			}
		}

	}


	public class Location {

		private long locationId;
		private LocationLevelEnum locationLevel;

		public Location(long locationId) {
			this.locationId = locationId;
			
			if (locationId == 0) {
				this.locationLevel = LocationLevelEnum.US;
			} else if (locationId < 0) {
				this.locationLevel = LocationLevelEnum.Region;
			} else if (locationId < 100) {
				this.locationLevel = LocationLevelEnum.State;
			} else {
				this.locationLevel = LocationLevelEnum.Agency;
			}

		}

		public long LocationId {
			get {return locationId;}
			set {locationId = value;}
		}

		public LocationLevelEnum LocationLevel {
			get {return locationLevel;}
		}

	}

	public class Time {

		private string timeId;
		private TimeLevelEnum timeLevel;
		private int cyMonth;
		private int fiscalYear;
		private int fiscalQuarter;
		private int fiscalMonth;
		private int calendarYear;
		private int calendarQuarter;
		private int calendarMonth;

		public Time(string timeId) {
			this.timeId = timeId.Trim().ToUpper();
			int year = Convert.ToInt32(this.timeId.Substring(0, 4));

			if (this.timeId.Length == 4) {
				this.timeLevel = TimeLevelEnum.Year;
				cyMonth = (year * 100) + 9;
			} else if (this.timeId.IndexOf("Q") > 0) {
				this.timeLevel = TimeLevelEnum.Quarter;
				int quarter = Convert.ToInt32(this.timeId.Substring(5, 1));
				cyMonth =  ((quarter == 1) ? (((year - 1) * 100) + 12) : (year * 100) +  ((quarter - 1) * 3));
			} else {
				this.timeLevel = TimeLevelEnum.Month;
				cyMonth = Convert.ToInt32(this.timeId);
			}

			calendarYear = cyMonth / 100;
			calendarMonth = cyMonth % 100;
			calendarQuarter = ((calendarMonth - 1) / 3) + 1;

			fiscalYear = (calendarMonth < 10) ? calendarYear : (calendarYear + 1);
			fiscalQuarter = (calendarQuarter == 4) ? 1 : (calendarQuarter + 1);
			fiscalMonth = (calendarMonth < 10) ? (calendarMonth + 3) : (calendarMonth - 9);
		}

		public string TimeId {
			get {return timeId;}
			set {timeId = value;}
		}

		public TimeLevelEnum TimeLevel {
			get {return timeLevel;}
		}

		public int CYMonth {
			get {return cyMonth;}
		}

		public int FiscalYear {
			get {return fiscalYear;}
		}

		public int FiscalQuarter {
			get {return fiscalQuarter;}
		}

		public int FiscalMonth {
			get {return fiscalMonth;}
		}

		public int CalendarYear {
			get {return calendarYear;}
		}

		public int CalendarQuarter {
			get {return calendarQuarter;}
		}
		
		public int CalendarMonth {
			get {return calendarMonth;}
		}

	}

	public class NdbDatabase {

		private string ndbDatabaseId, note, sqlDatabase;//ndb, 
		private int cyMonthStart, cyMonthEnd, cyMonthEnd366A;
		private System.DateTime lastUpdate;

		public NdbDatabase(string databaseId) {
			this.Load(databaseId);
		}

		private void Load(string databaseId) {
			string sql = @"
SELECT NdbDatabaseId, CYMonthStart, CYMonthEnd, CYMonthEnd366A, Note, LastUpdate, SqlDatabase
FROM TNdbDatabase
WHERE NdbDatabaseId = @databaseId
";
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@databaseId", SqlDbType.VarChar, 20)};
			parms[0].Value = databaseId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms)) {
				while (reader.Read()) {
					ndbDatabaseId = databaseId;
					cyMonthStart = reader.GetInt32(1);
					cyMonthEnd = reader.GetInt32(2);
					cyMonthEnd366A = reader.GetInt32(3);
					note = reader["Note"].ToString();
					lastUpdate = reader.IsDBNull(5) ? DateTimeConversion.UTCConversion.ConvertUTCToEST() : reader.GetDateTime(5);
					//sqlDatabase = reader.IsDBNull(6) ? "Pdb" : reader.GetString(6);
					sqlDatabase = reader.IsDBNull(6) ? SqlAccess.SqlDB_Analysis : reader.GetString(6);
				}
			}
		}

		public string NdbDatabaseId {
			get {return ndbDatabaseId;}
		}

		public int CYMonthStart {
			get {return cyMonthStart;}
		}

		public int CYMonthEnd {
			get {return cyMonthEnd;}
		}

		public int CYMonthEnd366A {
			get {return cyMonthEnd366A;}
		}

		public string Note {
			get {return note;}
		}

		public System.DateTime LastUpdate {
			get {return lastUpdate;}
		}

		public string SqlDatabase {
			get {return sqlDatabase;}
		}

	}

	public enum ProgramLevelEnum {
		MainProgram,
		Benefit,
		SubProgram
	}

	public enum LocationLevelEnum {
		US,
		Region,
		State,
		Agency
	}

	public enum TimeLevelEnum {
		Year,
		Quarter,
		Month
	}


	public sealed class NdbQueryDataAccess {

		

		public NdbQueryDataAccess() {}
		
		// Modified by Francis Zhu on 10/16/2007 to add elementAggregationLevelArray
		//public void GetElementLowestArray(string elementProgramString, ref string elementLowestString, ref ArrayList elementHighLevelArray, ref ArrayList elementMidLevelArray) {
		public void GetElementLowestArray(string elementProgramString, ref string elementLowestString, ref ArrayList elementHighLevelArray, ref ArrayList elementMidLevelArray, ref ArrayList elementAggregationLevelArray) 
		{

			StringBuilder str = new StringBuilder();
			StringBuilder sHigh = new StringBuilder();
			/*
			string sql = @"
SELECT DISTINCT CAST(CAST(FromElementId AS int) AS varchar(10)) + ':' + ISNULL(E.ProgramGroupType, '') + ':' + ISNULL(E.ProgramGroup, '')
FROM TElementCalculation EC 
INNER JOIN FSplitElement(@elementProgramString) E ON E.ElementId = EC.ElementId 
WHERE EC.CalculationType IN ('H','I') AND EC.ElementType = 'E'
UNION
SELECT CAST(ElementId AS varchar(10)) + ':' + ISNULL(E.ProgramGroupType, '') + ':' + ISNULL(E.ProgramGroup, '')
FROM FSplitElement(@elementProgramString) E
WHERE ElementId NOT IN (
SELECT EC.ElementId FROM TElementCalculation EC
INNER JOIN FSplitElement(@elementProgramString) E ON E.ElementId = EC.ElementId 
WHERE EC.CalculationType IN ('H','I') AND EC.ElementType = 'E')
			";
			*/
			/* //////////////////////////////////////////////////////////////////////////////
			 * Beginning of Modification
			 * 
			 * Modified by Francis Zhu on 10/16/2007 to allow 'C' calculationtype elementid in 
			 * TElementCalculation table to be selected. 
			 * 
			 * //////////////////////////////////////////////////////////////////////////////*/
			string sql = @"
SELECT DISTINCT CAST(CAST(FromElementId AS int) AS varchar(10)) + ':' + ISNULL(E.ProgramGroupType, '') + ':' + ISNULL(E.ProgramGroup, '')
FROM TElementCalculation EC 
INNER JOIN FSplitElement(@elementProgramString) E ON E.ElementId = EC.ElementId 
WHERE EC.CalculationType IN ('H','I','C') AND EC.ElementType = 'E'
UNION
SELECT CAST(ElementId AS varchar(10)) + ':' + ISNULL(E.ProgramGroupType, '') + ':' + ISNULL(E.ProgramGroup, '')
FROM FSplitElement(@elementProgramString) E
WHERE ElementId NOT IN (
SELECT EC.ElementId FROM TElementCalculation EC
INNER JOIN FSplitElement(@elementProgramString) E ON E.ElementId = EC.ElementId 
WHERE EC.CalculationType IN ('H','I','C') AND EC.ElementType = 'E')
			";
			// end of modification


			SqlParameter[] pElementLowest = new SqlParameter[] {new SqlParameter("@elementProgramString", SqlDbType.VarChar, 4000)};
			pElementLowest[0].Value = elementProgramString;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, pElementLowest) ) {
				while (reader.Read()) {
					str.Append(reader.GetString(0) + ",");
				}
				reader.Close();
			}
			elementLowestString = str.Remove(str.Length - 1, 1).ToString();
			/* //////////////////////////////////////////////////////////////////////////////
			 * Beginning of Modification
			 * 
			 * Modified by Francis Zhu on 10/16/2007 to allow 'C' calculationtype elementid in 
			 * TElementCalculation table to be selected. 
			 * 
			 * //////////////////////////////////////////////////////////////////////////////*/
			/*
			string sqlHigh = @"
SELECT DISTINCT EC.ElementId, EC.CalculationType FROM TElementCalculation EC INNER JOIN FSplitElement(@elementProgramString) E ON E.ElementId = EC.ElementId 
WHERE EC.CalculationType IN ('H', 'I') AND EC.ElementType = 'E'
";
*/
			string sqlHigh = @"
				SELECT DISTINCT EC.ElementId, EC.CalculationType FROM TElementCalculation EC INNER JOIN FSplitElement(@elementProgramString) E ON E.ElementId = EC.ElementId 
				WHERE EC.CalculationType IN ('H', 'I', 'C') AND EC.ElementType = 'E'
				";
			// end of modification

			SqlParameter[] pElementHigh = new SqlParameter[] {new SqlParameter("@elementProgramString", SqlDbType.VarChar, 4000)};
			pElementHigh[0].Value = elementProgramString;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlHigh, pElementHigh) ) {
				while (reader.Read()) {
					if (reader["CalculationType"].ToString() == NdbConstant.CalculationHigh) 
					{
						elementHighLevelArray.Add(reader["ElementId"].ToString());
					}
					// modified by Francis Zhu on 10/16/2007
					/*
					else {
						elementMidLevelArray.Add(reader["ElementId"].ToString());
					}*/
						
					else if (reader["CalculationType"].ToString() == NdbConstant.CalculationMiddle)
					{
						elementMidLevelArray.Add(reader["ElementId"].ToString());
					}
					else 
					{
						elementAggregationLevelArray.Add(reader["ElementId"].ToString());
					}
					// end of modifiction
				}
				reader.Close();
			}
		}

		public bool HasPTDElement(string elementString) {
			string sql = @"SELECT COUNT(1) FROM TElement WHERE ElementId IN (@elementString)";
			SqlParameter[] pHasPTDElement = new SqlParameter[] {new SqlParameter("@elementString", SqlDbType.VarChar, 4000)};
			pHasPTDElement[0].Value = elementString;
			return ((int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql, pHasPTDElement) > 0 ? true : false); 
		}

		public void GetFormula(long elementId, ref string formula, ref string select, ref string where, ref string condition) {

			StringBuilder fr = new StringBuilder();
			StringBuilder sl = new StringBuilder();
			StringBuilder wh = new StringBuilder();
			StringBuilder cn = new StringBuilder();

			// Modified by Francis Zhu on 10/16/2007 to add 'C' calculationtype
			/*string sql = @"
SELECT CAST(FromElementId AS varchar(20)), RTRIM(ISNULL(Operator, '')), RTRIM(ISNULL(Prefix, '')), RTRIM(ISNULL(Suffix, '')), ElementType
FROM TElementCalculation CALC
WHERE CALC.CalculationType IN ('H','I') AND CALC.ElementId = @elementId
ORDER BY CALC.CalculationOrder
			";
			*/
			string sql = @"
SELECT CAST(FromElementId AS varchar(20)), RTRIM(ISNULL(Operator, '')), RTRIM(ISNULL(Prefix, '')), RTRIM(ISNULL(Suffix, '')), ElementType
FROM TElementCalculation CALC
WHERE CALC.CalculationType IN ('H','I','C') AND CALC.ElementId = @elementId
ORDER BY CALC.CalculationOrder
			";
			// end of modification

			SqlParameter[] pElementId = new SqlParameter[] {new SqlParameter("@elementId", SqlDbType.Int)};
			pElementId[0].Value = elementId;

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, pElementId) ) {
				while (reader.Read()) {

					if(reader.GetString(4)=="E"){
						string element = ((int)Single.Parse(reader.GetString(0))).ToString();
						fr.Append(reader.GetString(2) + reader.GetString(1) + 'E' + element + reader.GetString(3));
						sl.Append("SUM(ISNULL(CASE ElementId WHEN " + element + " THEN CellValue END,0)) AS E" + element + ", ");
						wh.Append(element + ",");
						cn.Append(" AND E"+element+ " <> 0");
					}
					else{
						fr.Append(reader.GetString(2) + reader.GetString(1) + reader.GetString(0) + reader.GetString(3));
					}

				}
				reader.Close();
			}

			formula = fr.ToString();
			select = (sl.Length > 0) ? sl.Remove(sl.Length - 2, 2).ToString() : "";
			where = (wh.Length > 0) ? wh.Remove(wh.Length - 1, 1).ToString() : "";
			condition = (cn.Length > 0) ? cn.ToString() : "";
		}

	}

}
