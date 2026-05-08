using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;


namespace Ndb8.Business 
{
	/// <summary>
	/// Summary description for NdbSubmissionReportsfor425.
	/// </summary>
	public class NdbSubmissionReport425: NdbSubmissionReport
	{
		protected string _year;
		protected string _fyHeader;
		protected string _reportDate, _reportTime;
		protected string _fyTitle,_fyTitleDataSource;
		protected string _submissionTypeName;
		protected int _totalSheetNumber;			
		protected bool _ndata = false;		//if no data for selected criteria
		protected int _it = 0;		//step count
		protected string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN"};

		public NdbSubmissionReport425()
		{
			
			
		}
         
		protected string year
		{
			get { return _year; }
			set { _year = value; }
		}

		protected string fyHeader
		{
			get { return _fyHeader; }
			set { _fyHeader = value; }
		}

		protected string reportDate
		{
			get { return _reportDate; }
			set { _reportDate = value; }
		}

		protected string reportTime
		{
			get { return _reportTime; }
			set { _reportTime = value; }
		}

		protected string fyTitle
		{
			get { return _fyTitle; }
			set { _fyTitle = value; }
		}				
		protected string fyTitleDataSource
		{
			get { return _fyTitleDataSource; }
			set { _fyTitleDataSource = value; }
		}
		protected string submissionTypeName
		{

			get { return _submissionTypeName; }
			set { _submissionTypeName = value; }
		}
		protected int totalSheetNumber
		{
			get { return _totalSheetNumber; }
			set { _totalSheetNumber = value; }
		}
		
		protected bool ndata
		{
			get { return _ndata; }
			set { _ndata = value; }
		}
        
		protected int it
		{
			get { return _it; }
			set { _it = value; }
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			bool isMultipleGrant=false;			
			int  grantYearSpan=0; // grant year span  
			int  grantYear; //get from time tree
			int  onFiscalYear; //report year
			int fiscalYearDef; //the maximum report year for selected grant year
		    DataSet dsForm=GetReportInfo(this.ReportName);
			this.columnNumber="1";
            this.programId=dsForm.Tables[0].Rows[0].ItemArray.GetValue(0).ToString();
            string formIds=dsForm.Tables[0].Rows[0].ItemArray.GetValue(1).ToString();			
            fyTitleDataSource=dsForm.Tables[0].Rows[0].ItemArray.GetValue(2).ToString()+" - Submission Data";
			fyTitle=dsForm.Tables[0].Rows[0].ItemArray.GetValue(3).ToString();			
			this.TimeList = timeIn[0].ToString();
			int CYMonth=999999;
			if(timeIn[0].Length==6)
			{
				year = timeIn[0].Substring(0,4);
				if(timeIn[0].IndexOf("Q")>-1)
				{
					switch ( timeIn[0].Substring(4,2).ToUpper())
					{
						case "Q1":
							CYMonth=(Convert.ToInt32(timeIn[0].Substring(0,4))-1)*100+12;
							break;
						case "Q2":
							CYMonth= Convert.ToInt32(timeIn[0].Substring(0,4))*100+03;
							break;
						case "Q3":
							CYMonth=Convert.ToInt32(timeIn[0].Substring(0,4))*100+06;
							break;
						case "Q4":
							CYMonth= Convert.ToInt32(timeIn[0].Substring(0,4))*100+09;
							break;
						case "QF":
							CYMonth=Convert.ToInt32(timeIn[0].Substring(0,4))*100+09;
							break;
                        default:
                            CYMonth = Convert.ToInt32(timeIn[0].Substring(0, 4)) * 100 + 09;
                            break;

					}
				}
				else 
				{
					CYMonth=Convert.ToInt32(timeIn[0].ToString());
				}
			}
			else if(timeIn[0].Length==4)
			{
				year = timeIn[0];
				CYMonth=Convert.ToInt32(timeIn[0].ToString()+"09");

			}
           DataSet dsProgForm=GetProgramFormInfo(formIds,programId,CYMonth);
		   formId=dsProgForm.Tables[0].Rows[0].ItemArray.GetValue(0).ToString();
           submissionTypeName=GetSubmissionTypeName(formId,programId);

			if(dsProgForm.Tables[0].Rows[0].ItemArray.GetValue(1)!=DBNull.Value)
			{
				if (dsProgForm.Tables[0].Rows[0].ItemArray.GetValue(1).ToString().Equals("0"))
				{
					isMultipleGrant=false;
					grantYearSpan=0;
				}
				else 
				{
					if (dsProgForm.Tables[0].Rows[0].ItemArray.GetValue(2)!=DBNull.Value)
					{
						isMultipleGrant=true;
						grantYearSpan=Convert.ToInt32(dsProgForm.Tables[0].Rows[0].ItemArray.GetValue(2).ToString())-1;
					}
					else 
					{
						isMultipleGrant=true;
						grantYearSpan=1;
					}
				}
			}
			fyHeader = "GRANT YEAR " + year;
			grantYear= Convert.ToInt32(year); //get from time tree 
			fiscalYearDef = grantYear+grantYearSpan;
			forCYMonthStart=(grantYear-1)*100+10;
			if(isMultipleGrant) 
			{
				if(this.FiscalYear!="")
				{
					onFiscalYear=Convert.ToInt32(this.FiscalYear);                   
				}
				else 
				{
                   onFiscalYear=fiscalYearDef;
				}
				if(this.FiscalQuarter!="")
				{
					switch (this.FiscalQuarter)
					{
						case "Q1":	
							onCYMonthEnd = (onFiscalYear-1)*100 + 12;
							preOnCYMonthEnd = (onFiscalYear-1)*100 + 9;							
							break;
					
						case "Q2":	
							onCYMonthEnd =  onFiscalYear*100 + 3;
							preOnCYMonthEnd= (onFiscalYear-1)*100 + 12;							
							break;

						case "Q3":	
							onCYMonthEnd = onFiscalYear*100 + 6;
							preOnCYMonthEnd= onFiscalYear*100 + 3;														
							break;

						case "Q4":	
							onCYMonthEnd = onFiscalYear*100 + 9;
							preOnCYMonthEnd= onFiscalYear*100 + 6;	
							break;

					}
			
					if(onFiscalYear==grantYear)
					{						
						switch (this.FiscalQuarter)
						{
							case "Q1":	
								forCYMonthEnd = (onFiscalYear-1)*100 + 12;								
								break;

							case"Q2":
								forCYMonthEnd = onFiscalYear*100 + 3;
								preforCYMonthEnd = (onFiscalYear-1)*100 + 12;
								break;

							case"Q3":
								forCYMonthEnd =  onFiscalYear*100 + 6;
								preforCYMonthEnd = onFiscalYear*100 + 3;
								break;

							case"Q4":
								forCYMonthEnd = onFiscalYear*100 + 9;
								preforCYMonthEnd = onFiscalYear*100 + 6;
								break;

						}
					}
					else
					{
						forCYMonthEnd = grantYear*100 + 9;
						preforCYMonthEnd = grantYear*100 + 9;				
				
					}
 
				}
				else 
				{
					forCYMonthEnd = grantYear*100+9;
					onCYMonthEnd = onFiscalYear*100 + 9;
					preforCYMonthEnd =grantYear*100 + 6;
                    preOnCYMonthEnd=onFiscalYear*100 + 6;
					
				}
			}
			else 
			{
              onFiscalYear=grantYear;
			   switch (timeIn[0].Substring(4,2))
				{
					case "Q1":
						forCYMonthEnd = (onFiscalYear-1)*100 + 12; 
						onCYMonthEnd = (onFiscalYear-1)*100 +12;					
						break;
					case "Q2":
						preforCYMonthEnd=(onFiscalYear-1)*100+12;
						preOnCYMonthEnd=(onFiscalYear-1)*100 +12;
						forCYMonthEnd = onFiscalYear*100 + 3;	
						onCYMonthEnd = onFiscalYear*100 + 3;					
						break;
					case "Q3":
						preforCYMonthEnd=onFiscalYear*100+3;
						preOnCYMonthEnd=onFiscalYear*100 +3;
						forCYMonthEnd = onFiscalYear*100 +6;	
						onCYMonthEnd = onFiscalYear*100 + 6;					
						break;
					case "Q4":		
						preforCYMonthEnd=onFiscalYear*100+6;
						preOnCYMonthEnd=onFiscalYear*100 +6;	
						forCYMonthEnd =onFiscalYear*100+9;
						onCYMonthEnd = onFiscalYear*100+9;
						break;
					case "Q5":	
						preforCYMonthEnd=onFiscalYear*100+9;
						preOnCYMonthEnd=onFiscalYear*100 +9;
						forCYMonthEnd = onFiscalYear*100 + 9; 
						onCYMonthEnd = onFiscalYear*100 + 12;
						break;
					case "Q6":	
						preforCYMonthEnd=onFiscalYear*100+9;
						preOnCYMonthEnd=onFiscalYear*100 +12;
						forCYMonthEnd = onFiscalYear*100 + 9; 
						onCYMonthEnd = (onFiscalYear+1)*100 + 3;
						break;
					case "Q7":	
						preforCYMonthEnd=onFiscalYear*100+9;
						preOnCYMonthEnd=(onFiscalYear+1)*100 +3;
						forCYMonthEnd = onFiscalYear*100 + 9; 	
						onCYMonthEnd = (onFiscalYear+1)*100 + 6;
						break;
					case "Q8":	
						preforCYMonthEnd=onFiscalYear*100+9;
						preOnCYMonthEnd=(onFiscalYear+1)*100 +6;
						forCYMonthEnd = onFiscalYear*100 + 9; 	
						onCYMonthEnd = (onFiscalYear+1)*100 + 9;
						break;
				}

			}
			
			
			
				
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CannedReport425.xlsx", false);

			string location = this.LocationIn.Split(new Char[]{','})[0];
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			
			if (location == "X")
			{
				/******************************************
				 ALL - include States, Regions, and US
				*******************************************/
				//
				// Loop through each region and individual states within region
				//
				totalSheetNumber=8;

				xlApp.Worksheets[1].Cells[1,1].Value=fyTitleDataSource;				
				xlApp.Worksheets[1].Cells[2,2].Value=fyTitle;
				xlApp.Worksheets[1].Cells[3,2].Value = fyHeader;
				xlApp.Worksheets[1].Cells[1,6].Value = reportDate;
				xlApp.Worksheets[1].Cells[2,6].Value = reportTime;
				if (submissionTypeName.ToUpper().Equals("QUARTERLY"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="QTR";
				}
				else if (submissionTypeName.ToUpper().Equals("ANNUAL"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}
				else if (submissionTypeName.ToUpper().Equals("SEMI-ANNUAL"))
				{
                      xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}

				for(int j=1; j<8;j++)
				{
					xlApp.Worksheets[1].Copy();
				}
				xlApp.Worksheets[8].Cells[6,2].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[8].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[8].Name="US";
				for (int l = -8; l < -1; l++)
				{					
					ShowData(l.ToString(),forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				//US total
				ShowData("0",forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
			}
			
			else if (location.Equals("0")) 
			{
				totalSheetNumber=1;
				xlApp.Worksheets[1].Cells[1,1].Value=fyTitleDataSource;				
				xlApp.Worksheets[1].Cells[2,2].Value=fyTitle;
				xlApp.Worksheets[1].Cells[3,2].Value = fyHeader;
				xlApp.Worksheets[1].Cells[1,6].Value = reportDate;
				xlApp.Worksheets[1].Cells[2,6].Value = reportTime;
				xlApp.Worksheets[1].Cells[6,2].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[1].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[1].Name="US";
				if (submissionTypeName.ToUpper().Equals("QUARTERLY"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="QTR";
				}
				else if (submissionTypeName.ToUpper().Equals("ANNUAL"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}
				else if (submissionTypeName.ToUpper().Equals("SEMI-ANNUAL"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}
				ShowData("0",forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
			}
			else if (Convert.ToInt32(location) < 0) 
			{
				/**********
				 Region
				***********/
				DataSet ds;	
	
				xlApp.Worksheets[1].Cells[1,1].Value=fyTitleDataSource;				
				xlApp.Worksheets[1].Cells[2,2].Value=fyTitle;
				xlApp.Worksheets[1].Cells[3,2].Value = fyHeader;
				xlApp.Worksheets[1].Cells[1,6].Value = reportDate;
				xlApp.Worksheets[1].Cells[2,6].Value = reportTime;
				if (submissionTypeName.ToUpper().Equals("QUARTERLY"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="QTR";
				}
				else if (submissionTypeName.ToUpper().Equals("ANNUAL"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}
				else if (submissionTypeName.ToUpper().Equals("SEMI-ANNUAL"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}
				ds=GetPage(location,forCYMonthEnd,formId, programId);
				if (ds.Tables[0].Rows.Count>0) 
				{
					totalSheetNumber=2;
					xlApp.Worksheets[1].Copy();
					xlApp.Worksheets[2].Cells[6,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
					xlApp.Worksheets[2].Name="US";
					ShowData(location,forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				
					ShowData("0",forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				else 
				{	
					totalSheetNumber=1;				
					xlApp.Worksheets[1].ShowGridlines=0;
					ShowData(location,forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				
				}
				
			}
			else if (Convert.ToInt32(location) > 0) 
			{
				/**********
				 State
				***********/
				//
				//	Process the selected individual state
				//
				DataSet ds;	

				xlApp.Worksheets[1].Cells[1,1].Value=fyTitleDataSource;				
				xlApp.Worksheets[1].Cells[2,2].Value=fyTitle;
				xlApp.Worksheets[1].Cells[3,2].Value = fyHeader;
				xlApp.Worksheets[1].Cells[1,6].Value = reportDate;
				xlApp.Worksheets[1].Cells[2,6].Value = reportTime;
				if (submissionTypeName.ToUpper().Equals("QUARTERLY"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="QTR";
				}
				else if (submissionTypeName.ToUpper().Equals("ANNUAL"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}
				else if (submissionTypeName.ToUpper().Equals("SEMI-ANNUAL"))
				{
					xlApp.Worksheets[1].Cells[5,3].Value="YR";
				}
				ds=GetPage(location,forCYMonthEnd,formId,programId);
				if (ds.Tables[0].Rows.Count>0) 
				{
					totalSheetNumber=2;
					xlApp.Worksheets[1].Copy();
					xlApp.Worksheets[2].Cells[6,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
					xlApp.Worksheets[2].Name="US";
					//State and Regional total only
					ShowData(location,forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd); 
					//US total
					ShowData("0",forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				else 
				{
					totalSheetNumber=1;
					xlApp.Worksheets[1].ShowGridlines=0;
					ShowData(location,forCYMonthStart,forCYMonthEnd,onCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				

				}
			}
			return xlApp;
		}
		
		//show data on pages
		protected override void ShowData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth, int preEndForCYMonth, int preEndOnCYmonth)
		{
			DataSet dspage,ds;
			DataTable table1;
            int forCYMonth=0;
            int onCYMonth=0;
            int preforCyMonth=0;
            int preOnCYMonth=0;
			dspage = GetPage(location,endForCYmonth,formId,programId);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;			
			if(count==0)
			{
				ndata = true;
			}
			else 
			{
				ndata=false;
			}
			ds = GetData(location, formId,programId,columnNumber, stForCYmonth, endForCYmonth, endOnCYMonth);	//state data			
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();

					sheet.Cells[1,1].Value=fyTitleDataSource ;                    
					sheet.Cells[2,2].Value=fyTitle;
					sheet.Cells[3,2].Value = fyHeader;
					sheet.Cells[1,6].Value = reportDate;
					sheet.Cells[2,6].Value = reportTime;

					if(Convert.ToInt32(location)>0) 
					{
						DataSet dRegion=GetRegion(location);
						sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
						sheet.Cells[6,2].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
					}

						//if location tree is Region 
						//we will directly put the region value in the cell [2,1] and sheet name
					else if (Convert.ToInt32(location)<0)
					{
						sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
						sheet.Cells[6,2].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(location)];
					}	

					if(sheetNumber<2)	//if first page
					{
					
						sheet.Cells[7,2].Value = "There is no participated agencies.";
						for(int j = 0; j< 6; j++)	//clean page 
						{
							sheet.Cells[6+j,4].Value = null;
							sheet.Cells[6+j,5].Value = null;
						}
												
					}
					else	//write region name and sheet name
					{
						sheet.Cells[7,2].Value = "There is no participated agencies.";						
						for(int j = 0; j< 6; j++)	//clean page 
						{
							sheet.Cells[6+j,4].Value = null;
							sheet.Cells[6+j,5].Value = null;
						}
					}
					ndata = true;
					return;
				}
				else 
					ndata = false;
			} 
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[1,1].Value=fyTitleDataSource;				
				sheet.Cells[2,2].Value=fyTitle;
				sheet.Cells[3,2].Value = fyHeader;
				sheet.Cells[1,6].Value = reportDate;
				sheet.Cells[2,6].Value = reportTime;
				DataSet dsre;
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[2,1].Value = "NATIONAL";
					sheet.Name = "US";
				}
				else
				{
					
					//int p = 2;	//count regional pages number on bottom tag
							
					DataTable table2 = ds.Tables[0];	//state data table
			
					sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					
					for( int i =0; i < count; i++)		//loop page data
					{
						
						table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[i].ItemArray.GetValue(0) + "'";				        
						sheet.Cells[6+it,1].Value = (string) table1.Rows[i].ItemArray.GetValue(0);		//agencyid						
						sheet.Cells[6+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(2);		//name
			             
						DataView dv = table2.DefaultView;

						FormatData(sheet);

						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
				            double cellvalue = Convert.ToDouble(row[1]);
                            onCYMonth = Convert.ToInt32(row[9].ToString()); //onCYMonth
                            forCYMonth = Convert.ToInt32(row[6].ToString());//forCYMonth


                            if (submissionTypeName.ToUpper().Equals("QUARTERLY"))
							{
                                switch (row[6].ToString().Substring(4, 2))
                                {
                                    case "12":
                                        preforCyMonth = 0;
                                        preOnCYMonth = 0;
                                        break;
                                    case "03":
                                        preforCyMonth= (Convert.ToInt32(row[6].ToString().Substring(0, 4))-1)*100 + 12;
                                        preOnCYMonth = preforCyMonth;
                                        break;
                                    case "06":
                                        preforCyMonth = forCYMonth - 3;
                                        preOnCYMonth = preforCyMonth;
                                        break;
                                    case "09":
                                        if (onCYMonth == forCYMonth)
                                        {
                                            preforCyMonth = forCYMonth - 3;
                                            preOnCYMonth = preforCyMonth;
                                        }
                                        else
                                        {
                                            preforCyMonth = forCYMonth;
                                            switch (row[9].ToString().Substring(4, 2))
                                            {
                                                case "12":
                                                    preOnCYMonth = Convert.ToInt32(row[9].ToString().Substring(0, 4))  * 100 + 9;
                                                    break;
                                                case "09":
                                                    preOnCYMonth = Convert.ToInt32(row[9].ToString().Substring(0, 4)) * 100 + 6;
                                                    break;
                                                case "06":
                                                    preOnCYMonth = Convert.ToInt32(row[9].ToString().Substring(0, 4)) * 100 + 3;
                                                    break;
                                                case "03":
                                                    preOnCYMonth = (Convert.ToInt32(row[9].ToString().Substring(0, 4))-1) * 100 + 12;
                                                    break;
                                            }
                                        }
                                        break;
                                }
								switch(row[9].ToString().Substring(4,2))	//Qtr
								{
									case "12" : 									    
										sheet.Cells[6+it,3].Value = (Convert.ToInt32(row[9].ToString().Substring(0,4))+1).ToString() + " Q1";	//forcymonth                                      
										break;
									case "03" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " Q2";	//forcymonth
										break;
									case "06" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " Q3";	//forcymonth
										break;
									case "09" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " Q4";	//forcymonth
										break;
								}
							}
							else if (submissionTypeName.ToUpper().Equals("SEMI-ANNUAL"))
							{
                                switch (row[6].ToString().Substring(4, 2)) //forCYMonth
                                {                            
                                    case "03":
                                        preforCyMonth =0;
                                        preOnCYMonth = 0;
                                        break;              
                                    case "09":
                                        if (onCYMonth == forCYMonth)
                                        {
                                            preforCyMonth = forCYMonth - 6;
                                            preOnCYMonth = preforCyMonth;
                                        }
                                        else
                                        {
                                            preforCyMonth = forCYMonth;
                                            switch (row[9].ToString().Substring(4, 2))
                                            {                                              
                                                case "09":
                                                    preOnCYMonth = Convert.ToInt32(row[9].ToString().Substring(0, 4)) * 100 + 3;
                                                    break;
                                                case "03":
                                                    preOnCYMonth = (Convert.ToInt32(row[9].ToString().Substring(0, 4)) - 1) * 100 + 9;
                                                    break;
                                            }
                                        }
                                        break;
                                }
                                switch (row[9].ToString().Substring(4,2))	//Qtr
								{
									case "10" :
 									case "11" :
									case "12" :                                          									
									case "01" :
									case "02" :
									case "03" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " 1st Half";	//forcymonth
										break;
									case "04" :
									case "05" :
									case "06" :
									case "07" :
									case "08" :
									case "09" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4)  + " 2nd Half";	//forcymonth
										break;
								}
							}
							else if (submissionTypeName.ToUpper().Equals("ANNUAL"))
							{
                               
                                      if (onCYMonth == forCYMonth)
                                        {
                                            preforCyMonth = 0;
                                            preOnCYMonth = 0;
                                        }
                                        else
                                        {
                                            preforCyMonth = forCYMonth;
                                            
                                            preOnCYMonth = (Convert.ToInt32(row[9].ToString().Substring(0, 4)) - 1) * 100 + 9;
                                                                                                
                                        }
                                       

                                switch (row[9].ToString().Substring(4,2))
								{
									case "10" :
									case "11" :
									case "12" :
									  sheet.Cells[6+it,3].Value = (Convert.ToInt32(row[9].ToString().Substring(0,4))+1).ToString();	//forcymonth
										break;
									case "01" :
									case "02" :
									case "03" :
									case "04" :
									case "05" :
									case "06" :
									case "07" :
									case "08" :
									case "09" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4);	//forcymonth
										break;
								}
							}
							
							if(row[7].ToString().Equals("CLOSE"))
							{
								switch(row[9].ToString().Substring(4,2))	//Qtr
								{
									case "10":
									case "11":
									case "12" : 									    
										sheet.Cells[6+it,3].Value = (Convert.ToInt32(row[9].ToString().Substring(0,4))+1).ToString() + " F" + Convert.ToInt32(row[8]);
										break;
									case "01":
									case "02":
									case "03" : 
									case "04":
									case "05":
									case "06" : 
									case "07": 
									case "08": 										
									case "09" : 
										sheet.Cells[6+it,3].Value = row[9].ToString().Substring(0,4) + " F" + Convert.ToInt32(row[8]);;	//forcymonth
										break;
								}
							}

							if(rw.ToUpper().Equals("10D"))		
								sheet.Cells[6+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10E"))		
							{
								sheet.Cells[7+it,6].Value = cellvalue;
								
							}
							
							if(rw.ToUpper().Equals("10F"))		
								sheet.Cells[8+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10G"))		
								sheet.Cells[9+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10H"))		
								sheet.Cells[10+it,6].Value = cellvalue;							
						}

                        DataSet dsNetValue = GetSTNetData(table1.Rows[i].ItemArray.GetValue(0).ToString(), formId, programId, columnNumber, "10e", forCYMonth, onCYMonth, preforCyMonth, preOnCYMonth);

                        if (dsNetValue.Tables[0].Rows.Count > 0)
                        {
                            if (dsNetValue.Tables[0].Rows[0].ItemArray.GetValue(0) != DBNull.Value)
                            {
                                sheet.Cells[11 + it, 6].Value = dsNetValue.Tables[0].Rows[0].ItemArray.GetValue(0);
                            }
                        }
                        it =it + 7;		//next state												
					
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
				
				
				dsre = GetReData(location,formId,programId, columnNumber,stForCYmonth, endForCYmonth, endOnCYMonth);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
				FormatData(sheet);
										
				
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[1]);
								
					if(rw.ToUpper().Equals("10D"))		
						sheet.Cells[6+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10E"))
					{
						sheet.Cells[7+it,6].Value = cellvalue;
                      
					}
					if(rw.ToUpper().Equals("10F"))		
						sheet.Cells[8+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10G"))		
						sheet.Cells[9+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10H"))		
						sheet.Cells[10+it,6].Value = cellvalue;					
				}

                DataSet dsReNetValue = GetReNetData(location, formId, programId, columnNumber, "10e", stForCYmonth, endForCYmonth, endOnCYMonth, submissionTypeName.ToUpper());
                if (dsReNetValue.Tables[0].Rows.Count > 0)
                {
                    if (dsReNetValue.Tables[0].Rows[0].ItemArray.GetValue(0) != DBNull.Value)
                    {
                        sheet.Cells[11 + it, 6].Value = dsReNetValue.Tables[0].Rows[0].ItemArray.GetValue(0);
                    }
                }
            

            if (location.Equals("0"))	//US total
					sheet.Cells[6,2].Value = "NATIONAL TOTAL";
				else
					sheet.Cells[6+it,2].Value = "REGIONAL TOTAL";
					
				it = 0;
			}//end of no data
				
		}//end of void
		
		protected override void FormatData(SAWorksheet sheet)
		{
			if((it!=0))
			{
				for(int j = 0; j< 6; j++)	//copy cloum 4, 5
				{
					for(int r=1; r<7;r++)
					{
						sheet.Cells[6+it+j,r].Style = sheet.Cells[6+j,r].Style;
						sheet.Cells[6+it+j,r].Format = sheet.Cells[6+j,r].Format;
						if((r==4)||(r==5))
						{
							sheet.Cells[6+it+j,r].Value = sheet.Cells[6+j,r].Value;
						}
					}				
				}	
			}
		}

        /*
         * get SubmissionType based on formID and programID. 
         * 
         * SubmissionType can be 'Semi-Annual','Annual','Quarterly','Monthly'.
         * 
         * */
        protected string GetSubmissionTypeName(string formID, string programID)
		{
			StringBuilder sql = new StringBuilder(@" 
				select SubmissionTypeName from TProgram_Form_SubmissionType where SubmissionTypeID='Initial' and formID='$formID$' and programID='$programID$' 
               ");
			sql.Replace("$formID$", formID);
			sql.Replace("$programID$",programID);
			Object obj;
			obj=SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString,CommandType.Text, sql.ToString());
            //CR 2544
			if (obj==DBNull.Value||obj is null)
			{
				return "";
			}
			else 
			{
				return obj.ToString();
			}
            

		}
		protected override void GetTimeList() 
		{						

		}
		protected override void GetLocationList() 
		{			
		}

	}
}
