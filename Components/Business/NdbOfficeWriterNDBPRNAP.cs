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
    /// PUERTO RICO Nutrition Assistance Program
	/// </summary>
    public class NdbOfficeWriterNDBPRNAP : NdbOfficeWriterReport
	{
		#region KDReport data member 
		
		private int FIRST_DATA_ROW =6;//FIRST_DATA_ROW is the starting position to fill in the data 
		private int BLOCK_LENGTH =13;
		private int BLOCK_GAP = 1;
		private int BLOCK_COLUMN_NUMBER = 11; //The total Column Number is 11 in the output report
        private int iActiveMonth = 0;

        private string selectSql = " SELECT * FROM @MeasureTime";

		//formColumnMap stores elementIDs 
		private Hashtable formColumnMap = new Hashtable(); 
		//formRowMap stores Timelist(Oct,Nov,Dec,...,Sept
		private Hashtable[] formRowMap = new Hashtable[4];
        private Hashtable formRowSummary = new Hashtable();
        private SoftArtisans.OfficeWriter.ExcelWriter.Style locationLineStyle;
        private SoftArtisans.OfficeWriter.ExcelWriter.Style headerLineStyle;
        private SoftArtisans.OfficeWriter.ExcelWriter.Style footerLineStyle;
        private SoftArtisans.OfficeWriter.ExcelWriter.Style mergeLineStyle;
		private string timeStr;
        private int iFY;
        private int iBeginYear = 2014;
        private int iYrCount;
        private string[] strTimelist = new String[4];
        private string SummaryTimelist;
       

		#endregion

        public NdbOfficeWriterNDBPRNAP() 
		{
            this.ReportName = "NDBPRNAP";
		}

        /*		 
             * Put 130006: Participation Persons in the column 2
             * put 130011: Participation Households in the column 3
             * put 60036: Before FY2015, Benefit Issurance in the column 4 (elementID:130003) and during and after FY15, it will be blend value of elementID 60035
             * put 130701: Average Monthly Benefit Per Person in the column 5
             * put 130702: Average Monthly Benefit Per Household in the column 6	
             * put 133111+133112+133113=133701: Administration Costs in the column 7
             * put 133114: Nutrition Education in the column 8
             * put 133119: Benefit in the column 9
             * put 133066+133099=133702: PR Share of Admin in the column 10
             * put 133121: Total FNS Cost in the column 11
         */
		protected void init()
		{

            this.ElementList = "130006,130011,60036,130701,130702,133701,133114,133119,133702,133121";
            BuildMap();
            
			lookup = new Lookup();
		}

		public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
		{
            ExcelApplication xla = new ExcelApplication();
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/PRNAP.xlsx");
            xlt.Process();
            Workbook wb = xla.Open(xlt);
	
            //set up the location line style format
			locationLineStyle = wb.CreateStyle();
			locationLineStyle.Font.Bold = true;
            locationLineStyle.HorizontalAlignment = Style.HAlign.Left;

            headerLineStyle = wb.CreateStyle();
            headerLineStyle.Font.Bold = true;
            headerLineStyle.Font.Size = 10;
            headerLineStyle.Font.Name = "Arial";
            headerLineStyle.BackgroundColor = wb.Palette.GetClosestColor(216, 216, 216);

            footerLineStyle = wb.CreateStyle();
            footerLineStyle.Font.Bold = true;
            footerLineStyle.Font.Size = 10;
            footerLineStyle.Font.Name = "Arial";
            footerLineStyle.HorizontalAlignment = Style.HAlign.Left;

            mergeLineStyle = wb.CreateStyle();
            mergeLineStyle.BackgroundColor = wb.Palette.GetClosestColor(216, 216, 216);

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
            bindRegion(wb,wb.Worksheets[0], -7);
		}

       /*
		* Get All cellvalue for elementIDs:30708,30706,30703,3070260023 during the time period for all the states, regions and US.
		*/ 
		protected DataSet GetAllData(string strTimelist, int cutoffMonth)
		{
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, strTimelist, this.LocationList,cutoffMonth);
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql + selectSql);
		}


		/*
		 * for every region, we will fill in the data to every state and the region.
		 */
        protected void bindRegion(Workbook wb, Worksheet ws, int regionId)
        {

            int startRow = FIRST_DATA_ROW;
            int pageBreakCount = 0;
       
            DataSet ds = GetAllData(SummaryTimelist,Convert.ToInt32(timeStr));
            DataTable dt = ds.Tables[0];
            DataRow[] dr = dt.Select();
            pageBreakCount += bindSummaryDataBlock(wb, ws, ref startRow,dr);
            for (int i = 0; i < iYrCount; i++)
            {
                DataSet AllData = GetAllData(strTimelist[i],Convert.ToInt32(timeStr));
                DataTable table = AllData.Tables[0];
                DataRow[] stateData = table.Select();
                bindDataBlock(wb, ws, ref startRow, stateData,i);
            }
            writeNote(ws, startRow);
        }
        /// <summary>
        /// Get Summary section for each year.
        /// </summary>
        /// <param name="wb">wookbook</param>
        /// <param name="ws">Worksheet</param>
        /// <param name="StartRow">int</param>
        /// <param name="data">DataRow</param>
        /// <returns></returns>

        protected int bindSummaryDataBlock(Workbook wb, Worksheet ws, ref int StartRow, DataRow[] data)
        {

            // ws.Cells[StartRow-1,0].Style.l
            // return if there is no data
            if (data.Length <= 0)
            {
                ws.Cells[StartRow, 0].Value = " No data found.";
                ws.Cells[StartRow, 0].Style.HorizontalAlignment = Style.HAlign.Left;
                StartRow += (1 + BLOCK_GAP);
                return 0;
            }

            // fill in data to Array
            object[,] dataArray = new object[iYrCount, BLOCK_COLUMN_NUMBER];
            for (int rowIndex = 0; rowIndex < data.Length; rowIndex++)
            {
                string elementId = data[rowIndex]["ElementId"].ToString();
                decimal cellValue = Convert.ToDecimal(data[rowIndex]["CellValue"]);
                string timeId = data[rowIndex]["TimeId"].ToString();
                if (!formRowSummary.ContainsKey(timeId) || !formColumnMap.ContainsKey(elementId)) continue;
                int col = -1 + Convert.ToInt32(formColumnMap[elementId].ToString());
                int row = -1 + Convert.ToInt32(formRowSummary[timeId].ToString());
                if (col == 4 || col == 5)
                {
                    //for the year of selected month 
                    //it will divide by active month 
                    //otherwise it will divide by 12
                    if (Convert.ToInt32(timeId) == iFY)
                    {
                        if(iActiveMonth>0)
                        dataArray[row, col] = cellValue / iActiveMonth;
                    }
                    else
                        dataArray[row, col] = cellValue / 12;
                }
                else
                {
                    dataArray[row, col] = cellValue;
                }
            }

            /*
             * set format for given report 
             */

            cleanSummaryDataArray(ref dataArray);

            //create a area Worksheet.CreateArea(ByVal firstRow As Integer, ByVal firstColumn As Integer, ByVal numRows As Integer, ByVal numColumns As Integer) As Area
            // and then Area.ImportData(Object(,)) 
            // fill in the data to the sheet

            Area ar1 = ws.CreateArea(67, 0, iYrCount, BLOCK_COLUMN_NUMBER);
            CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
            properties.CopyFormatting = true;
            properties.CopyRowHeight = true;
            ws.CopyPaste(StartRow-1, 0, ar1, properties);

            Area ar2 = ws.CreateArea(StartRow - 1, 0,iYrCount, BLOCK_COLUMN_NUMBER);
            ar2.ImportData(dataArray);

            StartRow += (iYrCount + BLOCK_GAP);
            return 1;
        }


        protected int bindDataBlock(Workbook wb,Worksheet ws, ref int StartRow, DataRow[] data, int index)
		{

           
                Area ar = ws.CreateArea(StartRow - 2, 0, 1, 11);
                ar.ApplyStyle(headerLineStyle);
                ar.MergeCells();
                ws.Cells[StartRow - 2, 0].Value = "FY " + Convert.ToString(iFY + index - iYrCount + 1);
            
           // ws.Cells[StartRow-1,0].Style.l
			// return if there is no data
			if (data.Length <=0)
			{
				ws.Cells[StartRow,0].Value = " No data found.";
				ws.Cells[StartRow,0].Style.HorizontalAlignment =Style.HAlign.Left;
				StartRow += (1+BLOCK_GAP);
				return 0;
			}
			
			// fill in data to Array
			object[,] dataArray = new object[BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER];
			for(int rowIndex = 0;rowIndex < data.Length;rowIndex++) 
			{
				string elementId = data[rowIndex]["ElementId"].ToString();
				decimal cellValue = Convert.ToDecimal(data[rowIndex]["CellValue"]);
				string timeId = data[rowIndex]["TimeId"].ToString();
				if(!formRowMap[index].ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
				int col = -1+ Convert.ToInt32(formColumnMap[elementId].ToString());
				int row = -1+ Convert.ToInt32(formRowMap[index][timeId].ToString());
                dataArray[row, col] = cellValue;
                
			}

			/*
			 * set format for given report 
			 */ 

			cleanDataArray(ref dataArray,index);

            //create a area Worksheet.CreateArea(ByVal firstRow As Integer, ByVal firstColumn As Integer, ByVal numRows As Integer, ByVal numColumns As Integer) As Area
            // and then Area.ImportData(Object(,)) 
			// fill in the data to the sheet

            Area ar1 = ws.CreateArea(67, 0, BLOCK_LENGTH-1, BLOCK_COLUMN_NUMBER);
            CopyPasteProperties properties = wb.CreateCopyPasteProperties(CopyPasteProperties.CopyPasteType.None);
            properties.CopyFormatting = true;
            properties.CopyRowHeight = true;
            ws.CopyPaste(StartRow-1, 0, ar1, properties);

            Area ar2=ws.CreateArea(StartRow-1,0,BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER);
            ar2.ImportData(dataArray);
            for (int i = 0; i < BLOCK_LENGTH - 1; i++)
            {
                if ((i+1) % 3 > 0)
                {
                    for (int j = 6; j < 11; j++)
                    {
                        ws.Cells[StartRow - 1 + i, j].ClearContent();
                    }
                }
                if ((i+1) % 3 == 2)
                {
                    Area arClear = ws.CreateArea(StartRow - 1 + i - 1, 6, 2, 5);
                    arClear.ApplyStyle(mergeLineStyle);
                    arClear.MergeCells();
                    
                }
            }
		
			StartRow += (BLOCK_LENGTH + BLOCK_GAP-1);
			return 1;
		}


        protected void cleanSummaryDataArray(ref object[,] dataArray)
        {

            // put "--" for null cells
            for (
                int i = 0; i < iYrCount; i++)
                for (int j = 1; j < BLOCK_COLUMN_NUMBER; j++)
                    if (dataArray[i, j] == null) dataArray[i, j] = "--";

            // put timeId
            for (int j = 0; j < iYrCount; j++)
            {
                dataArray[j, 0] = "FY " + Convert.ToString(iFY - j);
            }
        }

       /*
		* DataArray includes 13 cellvalues in every column (Oct,Nov,....Sept and Total) 
		*/ 

		protected void cleanDataArray(ref object[,] dataArray, int index)
		{

			// put "--" for null cells
			for(int i=0;i<BLOCK_LENGTH-1;i++)
				for(int j=1;j<BLOCK_COLUMN_NUMBER;j++)
					if(dataArray[i,j]==null) dataArray[i,j]="--";

			// put timeId
			string thisYear = Convert.ToString(iFY+index-iYrCount+1);
			string prevYear = Convert.ToString(iFY+index-iYrCount);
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
            dataArray[11, 0] = "Sep " + thisYear;

		}

        /*
         * Add the footnotes in each worksheet
         */
		protected void writeNote(Worksheet ws, int startRow)
		{


            if (DataBaseName == NdbConstant.DB_ANALYSIS)
            {
                ws.Cells[0, 0].Value = "PUERTO RICO Nutrition Assistance Program/NAP - Analysis Data";
            }
            else
            {
                ws.Cells[0, 0].Value = "PUERTO RICO Nutrition Assistance Program/NAP - Public Use";
            }
            Area ar = ws.CreateArea(startRow - 2, 0, 1, 11);
            ar.SetRowHeight(0, 30);
            ar.ApplyStyle(footerLineStyle);
            ar.MergeCells();
            ws.Cells[startRow - 2, 0].Value = "All Data are Subject to Revision";
            ws.Cells[startRow - 2, 0].Style.HorizontalAlignment = Style.HAlign.Left;




            ws.Cells[1, 0].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("M") + ", "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("yyyy") + ")";
		}


        /*		 
            * Put 130006: Participation Persons in the column 2
            * put 130011: Participation Households in the column 3
            * put 60036: Before FY2015, Benefit Issurance in the column 4 (elementID:130003) and during and after FY15, it will be blend value of elementID 60035
            * put 130701: Average Monthly Benefit Per Person in the column 5
            * put 130702: Average Monthly Benefit Per Household in the column 6	
            * put 133111+133112+133113=133701: Administration Costs in the column 7
            * put 133114: Nutrition Education in the column 8
            * put 133119: Benefit in the column 9
            * put 133066+133099=133702: PR Share of Admin in the column 10
            * put 133121: Total FNS Cost in the column 11
        */

        // this.ElementList = "130006,130011,60035,130701,130702,133701,133114,133119,133702,133121";
        protected void BuildMap()
		{
			formColumnMap.Clear();
			formColumnMap.Add("130006",2);
			formColumnMap.Add("130011",3);
			formColumnMap.Add("60036",4);
			formColumnMap.Add("130701",5);
			formColumnMap.Add("130702",6);
            formColumnMap.Add("133701", 7);
            formColumnMap.Add("133114", 8);
            formColumnMap.Add("133119", 9);
            formColumnMap.Add("133702", 10);
            formColumnMap.Add("133121", 11);
		}

       
		/*
		 * get time from Oct until sept and put them into formRowMap hashtalbe
		 */
 
		protected override void GetTimeList() 
		{
			timeStr = this.TimeIn.Split(new Char[]{','})[0];
            //get the year, cutoof moneth. 
			int    timeId = Convert.ToInt32((TimeIn.ToString().Substring(0, 4)));
            int cutoffMonth = Convert.ToInt32((TimeIn.ToString().Substring(4, 2)));
            int beginMonth;

            if (cutoffMonth > 9)
            {
                iFY = timeId + 1;
            }
            else
            {
                iFY = timeId;
            }

            //This report will show maximum 4 years. 

            //if the selected year is more than 4 years compare with begin year (2014) 
            //we only show 4 years record until the selected year.
            //else we show all years record until the selected year.
            if ((iFY - 3) >= iBeginYear)
            {
                iYrCount = 4;
            }
            else
            {
                iYrCount = iFY - iBeginYear + 1;
            }

            //Get the Active Month until the selected month during the year
            beginMonth = (iFY - 1) * 100 + 10;
            iActiveMonth = GetActiveMonth(beginMonth, Convert.ToInt32(timeStr));

            //clear the hashtable 
            for (int i = 0; i <iYrCount; i++)
            {
                formRowMap[i] = new Hashtable();
                formRowMap[i].Clear();
            }

            //put the current year into the formRowMap[0];
            int cyMonth = 0;

            //put the previous years into the corresponding formRowMap[j]
            for (int j = 0; j < iYrCount-1; j++)
            {
                for (int k = 1; k <= 12; k++)
                {
                    cyMonth = (k <= 3) ? ((iFY-iYrCount+j) * 100 + (9 + k)) : ((iFY -iYrCount+j+1) * 100 + (k - 3));
                    strTimelist[j] += cyMonth.ToString() + ",";
                    formRowMap[j].Add(cyMonth.ToString(), k);
                }
            }

            //for the selected year, we will add all the months until the cutoff month in the StrTimeList[iYrCount-1]
			for ( int i = 1; i <=12;i++)
			{
				cyMonth = (i<=3)? ((iFY-1)*100+(9+i)):(iFY*100+(i-3));
                if (cyMonth <Convert.ToInt32(timeStr))
                {
                    strTimelist[iYrCount - 1] += cyMonth.ToString() + ",";
                }
                else if(cyMonth==Convert.ToInt32(timeStr))
                {
                    strTimelist[iYrCount - 1] += cyMonth.ToString();
                    
                }
				formRowMap[iYrCount-1].Add(cyMonth.ToString(), i);
			}
            for (int i = 1; i <= iYrCount; i++)
            {
                formRowSummary.Add(Convert.ToString(iFY - i + 1), i);
                if (i < iYrCount)
                {
                    SummaryTimelist += Convert.ToString(iFY - i + 1) + ",";
                }
                else
                {
                    SummaryTimelist += Convert.ToString(iFY - i + 1);
                }
            }
		}


        /*
         * set LocationList as Puerto Rico
         */

        protected override void GetLocationList() 
		{
            this.LocationList = "43";
		}

        /*
         *  Count the active months for the selected month during the year
         * */

        protected Int32 GetActiveMonth(int iBeginForCYMonth, int iEndForCYMonth)
        {
            StringBuilder strBuild = new StringBuilder();
            strBuild.Append(@"select Count(cyMonth) 
                            from S3..TMeasure130 
                            where cyMonth between $BeginForCYMonth$ and $EndForCYMonth$ and elementid=130006"
                            );
            strBuild.Replace("$BeginForCYMonth$", iBeginForCYMonth.ToString());
            strBuild.Replace("$EndForCYMonth$", iEndForCYMonth.ToString());
            return Convert.ToInt32(SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, strBuild.ToString()));
        }

	}
}