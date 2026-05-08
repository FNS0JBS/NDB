 using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{
	/// <summary>
	/// FSP Canned Report: KD2a Summary
	/// </summary>
    public class NdbOfficeWriterNDBFSPSBPP : NdbOfficeWriterReport
	{
		#region KDReport data member 
		
		private int FIRST_DATA_ROW =8;//FIRST_DATA_ROW is the starting position to fill in the data 
		private int BLOCK_LENGTH =14;
		private int BLOCK_GAP = 1;
		private int BLOCK_COLUMN_NUMBER; //The total Column Number in the output report
        private int iActiveMonth = 0;
       

        private string selectSql = " SELECT * FROM @MeasureTime WHERE RegionId = -8 ORDER BY StateId, RegionId "
			+   " SELECT * FROM @MeasureTime WHERE RegionId = -7 ORDER BY StateId, RegionId "
			+   " SELECT * FROM @MeasureTime WHERE RegionId = -6 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -5 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -4 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -3 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -2 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE LocationId = 0 ";

		private string[] locationName= {"NERO", "MARO","SERO","MWRO","SWRO","MPRO","WRO","US Summary"};

		//formColumnMap stores elementIDs 
		private Hashtable formColumnMap = new Hashtable(); 
		//formRowMap stores Timelist(Oct,Nov,Dec,...,Sept)
		private Hashtable formRowMap = new Hashtable();
        private SoftArtisans.OfficeWriter.ExcelWriter.Style totalLineStyle;
        private SoftArtisans.OfficeWriter.ExcelWriter.Style locationLineStyle;
		private string timeStr;

		#endregion

        public NdbOfficeWriterNDBFSPSBPP() 
		{
            this.ReportName = "NDBFSPSBPP";
		}


        /*	
         * For Analysis data Canned report (CR2137)
             * Put 30042: Part Households Regular ongoing in the column 2
             * put 30029: Part People Regular ongoing in the column 3
             * put 60029: Cost Regular ongoing in the column 4
             * put 30044: Part Households D-SNAP New Participation in the column 5
             * put 30031: Part People D-SNAP New Participation in the column 6	
             * put 60030: Cost D-SNAP New Participation in the column 7
             * put 30046: Part Households Disaster Supplements in the column 8
             * put 30033: Part People Disaster Supplements in the column 9
             * put 60031: Cost Disaster Supplements in the column 10
             * put 30049: Part Households Replacements in the column 11
             * put 30036: Part People Replacements in the column 12
             * put 60032: Part Households Replacements in the column 13
             * put 30052: Part Households Other in the column 14
             * put 30039: Part People Other in the column 15
             * put 60033: Cost Other in the column 16
             * put 30011: Part Households total in the column 17
             * put 30006: Part People total in the column 18
             * put 60034: Cost Total in the column 19
             * put 30711: Cost per Households Total in the column 20
             * put 30710: Cost per People Total in the column 21
         * 
         * For Public use Canned report (CR2150)
         *  * put 30011: Part Households total in the column 2
             * put 30006: Part People total in the column 3
             * put 60034: Cost Total in the column 4
             * put 30711: Cost per Households Total in the column 5
             * put 30710: Cost per People Total in the column 6
         */
		protected void init()
		{
            
            // CR2137 Requirement (Analysis Data Canned Report)
            if (this.ReportName.Equals("NDBFSPSBPA"))
            {
                this.ElementList = "30742,30729,60029,30744,30731,60030,30746,30733,60031,30749,30736,60032,30752,30739,60033,30708,30706,60034,30711,30710";
                BLOCK_COLUMN_NUMBER = 21;
            }
            // CR2150 Requirement (Public Use Canned Report). Only show 5 elements
            else if (this.ReportName.Equals("NDBFSPSBPP"))
            {
                this.ElementList = "30708,30706,60034,30711,30710";
                BLOCK_COLUMN_NUMBER = 6;
            }
            // CR2178 Requirement (Preload Canned Report). Only show 5 elements
            else if (this.ReportName.Equals("NDBFSPSBPR"))
            {
                this.ElementList = "30708,30706,60034,30711,30710";
                BLOCK_COLUMN_NUMBER = 6;
            }
            // CR2509 Requirement (Preload Canned Report). Only show 3 elements
            else if (this.ReportName.Equals("NDBFSPSBPRPEBTE"))
            {
                this.ElementList = "30758,30757,60059, 30760, 30759";
                BLOCK_COLUMN_NUMBER = 6;
            }
            else if (this.ReportName.Equals("NDBFSPSBPRPEBTO"))
            {
                this.ElementList = "30756,30755,60054";
                BLOCK_COLUMN_NUMBER = 4;
            }
            BuildMap();
            
			lookup = new Lookup();
		}

		public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
		{
            ExcelApplication xla = new ExcelApplication();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

            //CR2137 Requirement (Analysis Data Canned Report)
            if (this.ReportName.Equals("NDBFSPSBPA"))
            {
                xlt.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPSAfterFY2015.xlsx");
            }
            // CR2150 Requirement (Public Use Canned Report). Only show 5 elements.
            else if (this.ReportName.Equals("NDBFSPSBPP"))
            {
                xlt.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPSAfterFY2015Public.xlsx");
            }
            else if (this.ReportName.Equals("NDBFSPSBPR"))
            {
                xlt.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPSAfterFY2015Preload.xlsx");
            }
            else if (this.ReportName.Equals("NDBFSPSBPRPEBTE"))
            {
                xlt.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPSAfterFY2015Public.xlsx");
            }
            else if (this.ReportName.Equals("NDBFSPSBPRPEBTO"))
            {
                xlt.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPSPAfterFY2020Preload.xlsx");
            }
           
            xlt.Process();
            Workbook wb = xla.Open(xlt);

            //set up total Line Style format
			totalLineStyle =wb.CreateStyle();
            totalLineStyle.Border[Border.Part.Top].Style = Border.LineStyle.Thin;
            totalLineStyle.Font.Bold = true;
          
			
            //set up the location line style format
			locationLineStyle = wb.CreateStyle();
			locationLineStyle.Font.Bold = true;
            locationLineStyle.HorizontalAlignment = Style.HAlign.Left;
            locationLineStyle.BackgroundColor = wb.Palette.GetClosestColor(141, 180, 226);

			process(wb);
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt2.Open(xla, wb);
            xlt2.Process();
            return xlt2;
		}


		/*
		 * Initialize the elementIDs and put them into hashTable
		 * and get all data for these elementIDS in public databases
		 * and fill in them into excel file
		 */
        protected void process(Workbook wb)
		{
			//initialize base parameters
			init();

			DataSet AllData= GetAllData();

            for (int i = -8; i < -1; i++)
                bindRegion(wb,wb.Worksheets[i + 8], i, AllData.Tables[8 + i]);
			

			int startRow = FIRST_DATA_ROW;
			bindDataBlock(wb,wb.Worksheets[7], ref startRow, AllData.Tables[7].Select(), locationName[7]);
			writeNote(wb.Worksheets[7],startRow);

		}

       /*
		* Get All cellvalue for elementIDs:30708,30706,30703,3070260023 during the time period for all the states, regions and US.
		*/ 
		protected DataSet GetAllData()
		{
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, this.LocationList, lookup.GetReportCutOffTime(ReportName, DataBaseName));
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql + selectSql);
		}


		/*
		 * for every region, we will fill in the data to every state and the region.
		 */
        protected void bindRegion(Workbook wb,Worksheet ws, int regionId, DataTable table)
		{

			DataSet stateList = lookup.GetStateList(regionId);
	
			int startRow  = FIRST_DATA_ROW;
			int pageBreakCount = 0;
			for(int rowIndex = 0;rowIndex < stateList.Tables[0].Rows.Count;rowIndex++) 
			{
				string stateId = stateList.Tables[0].Rows[rowIndex]["StateId"].ToString();
				string stateName = stateList.Tables[0].Rows[rowIndex]["Name"].ToString();
				DataRow[] stateData = table.Select("locationId = '" + stateId +"'");
             
				pageBreakCount +=bindDataBlock(wb, ws, ref startRow, stateData,stateName);
                if ((pageBreakCount % 2) == 0)
                {
                    ws.InsertHorizontalPageBreak(ws.Cells[startRow - 2, 0]);
                }
			}
	
			DataRow[] regionData = table.Select("locationId = '" + regionId.ToString()+"'");
			pageBreakCount =bindDataBlock(wb, ws, ref startRow, regionData,locationName[regionId+8]);
			writeNote(ws,startRow);
		}


        protected int bindDataBlock(Workbook wb,Worksheet ws, ref int StartRow, DataRow[] data, string locationName)
		{
            
			// fill in location 
			ws.Cells[StartRow-1,0].Value=locationName;
            ws.Cells[StartRow - 1, 0].Style.Font.Size = 8;
            Area ar = ws.CreateArea(StartRow-1, 0, 1, BLOCK_COLUMN_NUMBER);
            ar.ApplyStyle(locationLineStyle);

            //CR 2509
			// return if there is no data
			//if (data.Length <=0)
			//{
			//	ws.Cells[StartRow,0].Value = " No data found.";
			//	ws.Cells[StartRow,0].Style.HorizontalAlignment =Style.HAlign.Left;
			//	StartRow += (1+BLOCK_GAP);
   			//	return 0;
			//}
			
			// fill in data to Array
			object[,] dataArray = new object[BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER];
			for(int rowIndex = 0;rowIndex < data.Length;rowIndex++) 
			{
				string elementId = data[rowIndex]["ElementId"].ToString();
				decimal cellValue = Convert.ToDecimal(data[rowIndex]["CellValue"]);
				string timeId = data[rowIndex]["TimeId"].ToString();
				if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
				int col = -1+ Convert.ToInt32(formColumnMap[elementId].ToString());
				int row = -1+ Convert.ToInt32(formRowMap[timeId].ToString());
                if (this.ReportName.Equals("NDBFSPSBPP")||this.ReportName.Equals("NDBFSPSBPR"))
                {
                    if (row==12 &&(col == 4 || col == 5))
                    {
                        dataArray[row, col] = cellValue / iActiveMonth;
                    }
                    else
                        dataArray[row, col] = cellValue;
                }
                else
                {
                    if (row==12 &&(col == 19 || col == 20))
                    {
                        dataArray[row, col] = cellValue / iActiveMonth;
                    }
                    else 
                    dataArray[row, col] = cellValue;
                }
                if (this.ReportName.Equals("NDBFSPSBPRPEBTO") )
                {
                    if (row == 12 && (col == 1 || col == 2))
                    dataArray[row, col] = "--";
                }
            }

			/*
			 * set format for given report 
			 */ 

			cleanDataArray(ref dataArray);

            //create a area Worksheet.CreateArea(ByVal firstRow As Integer, ByVal firstColumn As Integer, ByVal numRows As Integer, ByVal numColumns As Integer) As Area
            // and then Area.ImportData(Object(,)) 
            // fill in the data to the sheet
            
            
            Area ar1 = ws.CreateArea(8, 0, BLOCK_LENGTH - 1, BLOCK_COLUMN_NUMBER);
            CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
            properties.CopyFormatting = true;
            properties.CopyRowHeight = true;
            ws.CopyPaste(StartRow, 0, ar1, properties);

            Area ar2=ws.CreateArea(StartRow,0,BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER);
            ar2.ImportData(dataArray);

            //CR 2396
            string thisYear = this.TimeIn.Split(new Char[] { ',' })[0];
            if (thisYear == "2019")
            {
                CharacterRun characterRun = ws.Cells[StartRow + 3, 0].GetCharacters(9);
                characterRun.Font.ScriptStyle = Font.VerticalPosition.Superscript;
                characterRun = ws.Cells[StartRow + 4, 0].GetCharacters(9);
                characterRun.Font.ScriptStyle = Font.VerticalPosition.Superscript;
            }

            // format the total line and apply the totalLineStyle to the total line
            Area ar3 = ws.CreateArea(StartRow + BLOCK_LENGTH - 2, 0, 1, BLOCK_COLUMN_NUMBER);
            ar3.ApplyStyle(totalLineStyle);
           
			StartRow += (BLOCK_LENGTH + BLOCK_GAP);
			return 1;
		}

       /*
		* DataArray includes 13 cellvalues in every column (Oct,Nov,....Sept and Total) 
		*/ 

		protected void cleanDataArray(ref object[,] dataArray)
		{

			// put "--" for null cells
			for(int i=0;i<BLOCK_LENGTH-1;i++)
				for(int j=1;j<BLOCK_COLUMN_NUMBER;j++)
					if(dataArray[i,j]==null) dataArray[i,j]="--";

			// put timeId
			string thisYear = this.TimeIn.Split(new Char[]{','})[0];
			string prevYear = (Convert.ToInt32(thisYear)-1).ToString();
			dataArray[0,0] = "Oct "+ prevYear;
			dataArray[1,0] = "Nov " + prevYear;
			dataArray[2,0] = "Dec " + prevYear;
			dataArray[3,0] = "Jan " + thisYear;
			dataArray[4,0] = "Feb " + thisYear;
			dataArray[5,0] = "Mar " + thisYear;
			dataArray[6,0] = "Apr " + thisYear;
			dataArray[7,0] = "May " + thisYear;
			dataArray[8,0] = "Jun " + thisYear;
			dataArray[9,0] = "Jul " + thisYear;
			dataArray[10,0] = "Aug " + thisYear;
			dataArray[11,0] = "Sep " + thisYear;
			dataArray[12,0] = "Total";

            //CR 2396
            if (thisYear == "2019")
            {
                dataArray[3, 0] = dataArray[3, 0] + " /2";
                dataArray[4, 0] = dataArray[4, 0] + " /2";
            }
        }

        /*
         * Add the footnotes in each worksheet
         */
		protected void writeNote(Worksheet ws, int startRow)
		{
            //CR 2509
            if (this.ReportName.Equals("NDBFSPSBPRPEBTO"))
            {
               
                ws.Cells[startRow - 1, 0].Value = "Footnotes:";
                Area ar1 = ws.CreateArea(startRow, 0, 1, BLOCK_COLUMN_NUMBER+1);
                ar1.SetRowHeight(0, 15);
                ar1.MergeCells();
                Area ar2 = ws.CreateArea(startRow+1, 0, 1, BLOCK_COLUMN_NUMBER+1);
                ar2.SetRowHeight(0, 25);
                ar2.MergeCells();
                Area ar3 = ws.CreateArea(startRow+2, 0, 1, BLOCK_COLUMN_NUMBER+1);
                ar3.SetRowHeight(0, 55);
                ar3.MergeCells();
                Area ar4 = ws.CreateArea(startRow+3, 0, 1, BLOCK_COLUMN_NUMBER+1);
                ar4.SetRowHeight(0, 35);
                ar4.MergeCells();
                ws.Cells[startRow, 0].Style.WrapText = true;
                ws.Cells[startRow, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                ws.Cells[startRow + 1, 0].Style.WrapText = true;
                ws.Cells[startRow + 1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                ws.Cells[startRow + 2, 0].Style.WrapText = true;
                ws.Cells[startRow + 2, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                ws.Cells[startRow + 3, 0].Style.WrapText = true;
                ws.Cells[startRow + 3, 0].Style.HorizontalAlignment = Style.HAlign.Left;

                //ws.Cells[startRow,0].Value = "1. \"Total Participation\" (Households and Persons) excludes the counts of participation for Disaster Supplements and Replacements. The participation data reflected in those categories are a subset of the \"Regular Ongoing\" participation category.";
                ws.Cells[startRow, 0].Value = "ALL DATA SUBJECT TO REVISION";
                ws.Cells[startRow + 1, 0].Value = "1. States tend to distribute multiple months of P-EBT benefits in a single issuance. Benefits distributed in June, for example, may represent the value of P-EBT benefits for participants’ virtual school days in the months of March through May.";
                ws.Cells[startRow + 2, 0].Value = "2. Because states distribute multiple months of benefits in a single issuance, participant counts must be interpreted with caution. Participants who receive a combined P-EBT benefit in June for the months of March through May will appear in the participant count for June only. A household or person who receives a combined benefit for March and April in June, and a second combined benefit for May and June in July will appear in the June and July participant counts. As result, the number of P-EBT beneficiaries is much greater than any single monthly count, but summing the participant counts across months will overstate the number of beneficiaries.";
                ws.Cells[startRow + 3, 0].Value = "3. States issue P-EBT benefits to individual children in cases when they are unable to group children into household units. This is sometimes an issue where P-EBT beneficiaries are not SNAP recipients. Because these children are counted as separate households, the household count in this table overstates the number of unique household beneficiaries.";

                //CR 2396 Add one more footnote for 2019 only
                string thisyear = this.TimeIn.Split(new Char[] { ',' })[0];
               
                for (int i = 0; i <= 5; i++)
                {
                    ws.Cells[startRow + i - 1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                    ws.Cells[startRow + i - 1, 0].Style.Font.Size = 8;
                }

                //if (this.ReportName.Equals("NDBFSPSBPRPEBTO"))
                    ws.Cells[1, 0].Value = "SNAP Monthly State Participation and Benefit Summary P-EBT/Other Only - Public Data, Fiscal Year " + timeStr;
                //else if(this.ReportName.Equals("NDBFSPSBPRPEBTE"))
                //    ws.Cells[1, 0].Value = "SNAP Monthly State Participation and Benefit Summary P-EBT/Other Excluded - Public Data, Fiscal Year " + timeStr;
                ws.Cells[0, BLOCK_COLUMN_NUMBER].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            }
            else if (this.ReportName.Equals("NDBFSPSBPRPEBTE"))
            {
                ws.Cells[startRow - 1, 0].Value = "Footnotes:";
                ws.Cells[startRow, 0].Value = "ALL DATA SUBJECT TO REVISION";
                Area ar1 = ws.CreateArea(startRow+1, 0, 1, BLOCK_COLUMN_NUMBER);
                ar1.SetRowHeight(0, 25);
                ar1.MergeCells();
                ws.Cells[startRow+1, 0].Style.WrapText = true;
                ws.Cells[startRow+1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                ws.Cells[startRow+1, 0].Value = "1. \"Total Participation\" (Households and Persons) excludes the counts of participation for Disaster Supplements and Replacements. The participation data reflected in those categories are a subset of the \"Regular Ongoing\" participation category.";
                ws.Cells[1, 0].Value = "SNAP Monthly State Participation and Benefit Summary P-EBT/Other Excluded - Public Data, Fiscal Year " + timeStr;
                ws.Cells[0, BLOCK_COLUMN_NUMBER - 1].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                for (int i = 0; i <= 3; i++)
                {
                    ws.Cells[startRow + i - 1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                    ws.Cells[startRow + i - 1, 0].Style.Font.Size = 8;
                }

            }
            else
            {
                ws.Cells[startRow - 1, 0].Value = "Footnotes:";
                Area ar1 = ws.CreateArea(startRow, 0, 1, BLOCK_COLUMN_NUMBER);
                ar1.SetRowHeight(0, 25);
                ar1.MergeCells();
                ws.Cells[startRow, 0].Style.WrapText = true;
                ws.Cells[startRow, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                ws.Cells[startRow, 0].Value = "1. \"Total Participation\" (Households and Persons) excludes the counts of participation for Disaster Supplements and Replacements. The participation data reflected in those categories are a subset of the \"Regular Ongoing\" participation category.";

                //CR 2396 Add one more footnote for 2019 only
                string thisyear = this.TimeIn.Split(new Char[] { ',' })[0];
                if (thisyear == "2019")
                {
                    Area ar2 = ws.CreateArea(startRow + 1, 0, 4, BLOCK_COLUMN_NUMBER);
                    //ar2.SetRowHeight(0, 25);
                    ar2.MergeCells();
                    ws.Cells[startRow + 1, 0].Style.WrapText = true;
                    ws.Cells[startRow + 1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                    ws.Cells[startRow + 1, 0].Style.VerticalAlignment = Style.VAlign.Top;
                    ws.Cells[startRow + 1, 0].Value = "2. Due to the partial Federal government shutdown, most of the February 2019 SNAP benefits were issued early in the month of January 2019.  This was done to ensure SNAP recipients would receive their February 2019 benefits in a timely manner.  As a result, January 2019's benefits will show a significant increase over the previous month and February 2019's benefits will show significantly less than January 2019.";
                    ws.Cells[startRow + 1, 0].Style.Font.Size = 8;
                }


                //if (Convert.ToInt32(thisyear) > 2019)
                //{
                //    Area ar2 = ws.CreateArea(startRow + 1, 0, 4, BLOCK_COLUMN_NUMBER);
                //    //ar2.SetRowHeight(0, 25);
                //    ar2.MergeCells();
                //    ws.Cells[startRow + 1, 0].Style.WrapText = true;
                //    ws.Cells[startRow + 1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                //    ws.Cells[startRow + 1, 0].Style.VerticalAlignment = Style.VAlign.Top;
                //    ws.Cells[startRow + 1, 0].Value = "2. FNS’s preliminary data also shows that some States are incorrectly combining PEBT and SNAP participation and issuance in their monthly reporting to the Agency.  FNS is currently working with its State partners to clarify reporting guidance for PEBT to correct these reporting issues.  This will include requiring States to revise prior month reporting to correct errors as appropriate.";
                //    ws.Cells[startRow + 1, 0].Style.Font.Size = 8;
                //}
                for (int i = 0; i <= 1; i++)
                {
                    ws.Cells[startRow + i - 1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                    ws.Cells[startRow + i - 1, 0].Style.Font.Size = 8;
                }

                if (DataBaseName == NdbConstant.DB_ANALYSIS)
                {
                    ws.Cells[1, 0].Value = "SNAP Monthly State Participation and Benefit Summary - Analysis Data, Fiscal Year " + timeStr;
                }
                else if (DataBaseName == NdbConstant.DB_PUBLIC)
                {
                    ws.Cells[1, 0].Value = "SNAP Monthly State Participation and Benefit Summary - Public Data, Fiscal Year " + timeStr;
                }
                else
                {
                    ws.Cells[1, 0].Value = "SNAP Monthly State Participation and Benefit Summary - Public Data, Fiscal Year " + timeStr;
                }
                //if (this.ReportName.Equals("NDBFSPSBPRPEBTE"))
                //    ws.Cells[1, 0].Value = "SNAP Monthly State Participation and Benefit Summary P-EBT/Other Excluded - Public Data, Fiscal Year " + timeStr;
                ws.Cells[0, BLOCK_COLUMN_NUMBER - 1].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            }
		}


        /*	
         * For Analysis data Canned report (CR2137)
             * Put 30042: Part Households Regular ongoing in the column 2
             * put 30029: Part People Regular ongoing in the column 3
             * put 60029: Cost Regular ongoing in the column 4
             * put 30044: Part Households D-SNAP New Participation in the column 5
             * put 30031: Part People D-SNAP New Participation in the column 6	
             * put 60030: Cost D-SNAP New Participation in the column 7
             * put 30046: Part Households Disaster Supplements in the column 8
             * put 30033: Part People Disaster Supplements in the column 9
             * put 60031: Cost Disaster Supplements in the column 10
             * put 30049: Part Households Replacements in the column 11
             * put 30036: Part People Replacements in the column 12
             * put 60032: Part Households Replacements in the column 13
             * put 30052: Part Households Other in the column 14
             * put 30039: Part People Other in the column 15
             * put 60033: Cost Other in the column 16
             * put 30011: Part Households total in the column 17
             * put 30006: Part People total in the column 18
             * put 60034: Cost Total in the column 19
             * put 30711: Cost per Households Total in the column 20
             * put 30710: Cost per People Total in the column 21
         * 
         * For Public use Canned report (CR2150)
         *  * put 30011: Part Households total in the column 2
             * put 30006: Part People total in the column 3
             * put 60034: Cost Total in the column 4
             * put 30711: Cost per Households Total in the column 5
             * put 30710: Cost per People Total in the column 6
         */
        protected void BuildMap()
		{
			formColumnMap.Clear();

            // CR2137 Requirement (Analysis Data Canned Report)
            if (this.ReportName.Equals("NDBFSPSBPA"))
            {
                formColumnMap.Add("30742", 2);
                formColumnMap.Add("30729", 3);
                formColumnMap.Add("60029", 4);
                formColumnMap.Add("30744", 5);
                formColumnMap.Add("30731", 6);
                formColumnMap.Add("60030", 7);
                formColumnMap.Add("30746", 8);
                formColumnMap.Add("30733", 9);
                formColumnMap.Add("60031", 10);
                formColumnMap.Add("30749", 11);
                formColumnMap.Add("30736", 12);
                formColumnMap.Add("60032", 13);
                formColumnMap.Add("30752", 14);
                formColumnMap.Add("30739", 15);
                formColumnMap.Add("60033", 16);
                formColumnMap.Add("30708", 17);
                formColumnMap.Add("30706", 18);
                formColumnMap.Add("60034", 19);
                formColumnMap.Add("30711", 20);
                formColumnMap.Add("30710", 21);
            }
            // CR2150 Requirement (Public Use Canned Report). Only show 5 elements.
            else if (this.ReportName.Equals("NDBFSPSBPP") || this.ReportName.Equals("NDBFSPSBPR"))
            {
                formColumnMap.Add("30708", 2);
                formColumnMap.Add("30706", 3);
                formColumnMap.Add("60034", 4);
                formColumnMap.Add("30711", 5);
                formColumnMap.Add("30710", 6);
            }
            else if (this.ReportName.Equals("NDBFSPSBPRPEBTE"))
            {
                formColumnMap.Add("30758", 2);
                formColumnMap.Add("30757", 3);
                formColumnMap.Add("60059", 4);
                formColumnMap.Add("30760", 5);
                formColumnMap.Add("30759", 6);
            }
            else if (this.ReportName.Equals("NDBFSPSBPRPEBTO"))
            {
                formColumnMap.Add("30756", 2);
                formColumnMap.Add("30755", 3);
                formColumnMap.Add("60054", 4);
            }

        }

       
		/*
		 * get time from Oct until sept and put them into formRowMap hashtalbe
		 */
 
		protected override void GetTimeList() 
		{
			timeStr = this.TimeIn.Split(new Char[]{','})[0];
			int    timeId = Convert.ToInt32(timeStr.ToString());

			int    cyMonth = 0;
			formRowMap.Clear();
			for ( int i = 1; i <=12;i++)
			{
				cyMonth = (i<=3)? ((timeId-1)*100+(9+i)):(timeId*100+(i-3));
				this.TimeList += cyMonth.ToString() + ",";
				formRowMap.Add(cyMonth.ToString(), i);
			}
			this.TimeList  += timeStr;
			formRowMap.Add(timeStr,13);
            int beginForCYMonth = (timeId - 1) * 100 + 10;
            int cutoffMonth = lookup.GetNdbCutOffTime(this.DataBaseName) +1;
            if (cutoffMonth > (timeId) * 100 + 9)
            {
                iActiveMonth = 12;

            }
            else
            {
                iActiveMonth = GetActiveMonth(beginForCYMonth, cutoffMonth);
                iActiveMonth = iActiveMonth % 100 > 9 ? (iActiveMonth % 100 - 9) : (iActiveMonth % 100 + 3);
                
            }
		}

        
          /*
		   * Get states from every region
		   */ 

		protected override void GetLocationList() 
		{
			this.LocationList = lookup.GetStateByRegion(-8) + lookup.GetStateByRegion(-7) +lookup.GetStateByRegion(-6) 
				+lookup.GetStateByRegion(-5) +lookup.GetStateByRegion(-4) +lookup.GetStateByRegion(-3) +lookup.GetStateByRegion(-2) 
				+"-8,-7,-6,-5,-4,-3,-2,0";
		}

        protected Int32 GetActiveMonth(int iBeginForCYMonth, int iEndForCYMonth)
        {
            StringBuilder strBuild = new StringBuilder();
            strBuild.Append(@"select max(cyMonth) 
                            from S3..TMeasure030 
                            where cyMonth between $BeginForCYMonth$ and $EndForCYMonth$ and elementid=30006"
                            );
            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            return Convert.ToInt32(SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString()));
        }


	}
}