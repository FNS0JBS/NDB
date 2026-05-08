/*
 * EARSR9
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/EARSR9.cs 2     6/04/13 5:32p Jshi $
 * Total Number of SNAP-ED Delivery Sites/Locations
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;




namespace Ndb8.Business 
{

	public class NdbEARSR9: NdbReport 
	{
		protected int cyMonth;	//store selected time
		protected string cy;	//store selected time
		protected int sheetNumber;
		protected string locationId;	//location
		bool all = false;		//select US
		
		DataTable tablepage, tabledata, tablest, tablere, tableus;
		protected string res = "";	//region shortname
						
		SAWorksheet sheet;
		private string[] reName = {"NERO","MARO","SERO","MWRO","SWRO","MPRO","WRO","DOD"};
		
		string con = NdbConfiguration.ConnectionString;

		int nRowCount;
			
		
		public NdbEARSR9() 
		{
			sheetNumber = 0;
		}


		public override SAExcelApplication GenerateWorkBook() 
		{
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/EARSR9.xlsx",false);
			locationId = LocationIn.Replace(",","");
			
			if(Convert.ToInt64(locationId)==0)
			{
				DataSet dspage = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPage(locationId,cyMonth));	//layout data 
				tablepage = dspage.Tables[0];
				nRowCount = tablepage.Rows.Count;
				
				if (nRowCount==0)
				{
					sheet= createOneSheet();
					sheet.Cells[5 ,1].Value = "No data found for the selected criteria";
					for(int i = 24; i<82;i++)
						sheet.Cells.set_RowHeight(i,0);
				}	
				else 
				{
					all = true;
					for(int i = -8; i < -1; i++)
						PutData(xlApp,i.ToString(), cyMonth);
					PutData(xlApp,"0", cyMonth);
				}
			}
			else
				PutData(xlApp,locationId, cyMonth);
				
			
			for(int i=sheetNumber+1; i <62; i++)
				xlApp.Worksheets[i].Visible = SAXlSheetVisibility.saxlSheetVeryHidden;

			return xlApp;
		}

		
		private void PutData(SAExcelApplication xl, string locationId, int cyMonth) 
		{
			if(Convert.ToInt64(locationId)==0)
			{
				sheet= createOneSheet();
				sheet.Cells[2 ,1].Value = "US Total";
				
				DataSet USdata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetREData(locationId));	//get US data
				
				sheet.Name = "US";
				tableus = USdata.Tables[0];
				DataView dv = tableus.DefaultView;
					
				pu(sheet, dv);
			}
			else
			{
				
				DataSet dspage = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPage(locationId,cyMonth));	//layout data 
				tablepage = dspage.Tables[0];
				int nRowCount = tablepage.Rows.Count;
				
				if (nRowCount==0)
				{
					if(!all)
					{
						sheet= createOneSheet();
						sheet.Cells[5 ,1].Value = "No data found for the selected criteria";
						for(int i = 24; i<82;i++)
							sheet.Cells.set_RowHeight(i,0);
					}
					return;
				}
				
				string staten = tablepage.Rows[0].ItemArray.GetValue(1).ToString();
				string reId = tablepage.Rows[0].ItemArray.GetValue(0).ToString();
				res = reName[8 + Convert.ToInt32(reId)];
				
				if(Convert.ToInt64(locationId)>0)
				{
					DataSet dsdata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetIAData(locationId));	//get IA data
		
					
					tabledata = dsdata.Tables[0];
									
					for(int index = 0; index < nRowCount; index++)	//loop for each agency name
					{
						sheet= createOneSheet();
						sheet.Cells[2 ,1].Value = "Region: " + res;
						sheet.Cells[3 ,1].Value = "State: " + staten;
						string IAId = Convert.ToString(tablepage.Rows[index].ItemArray.GetValue(3)); 
						sheet.Name = IAId;
						tabledata.DefaultView.RowFilter = "AgencyId = '" + (string) tablepage.Rows[index].ItemArray.GetValue(3) + "'";
						DataView dv = tabledata.DefaultView;
						sheet.Cells[4 ,1].Value = "IA: " + IAId;
						pu(sheet, dv);
						
					}	//end of for loop
				}
				
				if(Convert.ToInt64(locationId)>0&&Convert.ToInt64(locationId)<100||Convert.ToInt64(locationId)<0)
				{
					if(Convert.ToInt64(locationId)>0&&Convert.ToInt64(locationId)<100)
						nRowCount = 1;
					for(int index = 0; index < nRowCount; index++)	//loop for each agency name
					{
						staten = tablepage.Rows[index].ItemArray.GetValue(1).ToString();
						sheet= createOneSheet();
						sheet.Cells[2 ,1].Value = "Region: " + res;
						sheet.Cells[3 ,1].Value = "State: " + staten;
						DataSet stdata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetSTData(locationId));	//get ST data
						sheet.Name = staten;
					
						tablest = stdata.Tables[0];
						tablest.DefaultView.RowFilter = "StateId = '" + tablepage.Rows[index].ItemArray.GetValue(2) + "'";
						DataView dv = tablest.DefaultView;
					
						pu(sheet, dv);
					}
				}
				
				if(Convert.ToInt64(locationId)<0)
				{
					sheet= createOneSheet();
					sheet.Cells[2 ,1].Value = "Region: " + res;
				
					DataSet redata = SqlAccess.ExecuteDataset(con, CommandType.Text, GetREData(locationId));	//get RE data
					
					sheet.Name = res;
					tablere = redata.Tables[0];
					tablere.DefaultView.RowFilter = "regionid = '" + tablepage.Rows[0].ItemArray.GetValue(0) + "'";
					DataView dv = tablere.DefaultView;
					
					pu(sheet, dv);
				
				}
			}
		}


		private void pu(SAWorksheet sheet, DataView dv)
		{
			decimal cellvalue1 = 0;
			decimal cellvalue2 = 0;
			

			foreach (DataRowView row in dv)	//loop for get data
			{
				string el = row[0].ToString();
				decimal cellvalue = Convert.ToDecimal(row[1]);
									
				
				if(el.Equals("75098")||el.Equals("75099")||el.Equals("75100")||el.Equals("75101"))
				{
					cellvalue1 = cellvalue1 + cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75078"))
				{
					sheet.Cells[7, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75079"))
				{
					sheet.Cells[8, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75091"))
				{
					sheet.Cells[9, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75081"))
				{
					sheet.Cells[10, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75082"))
				{
					sheet.Cells[11, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75083"))
				{
					sheet.Cells[12, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75084"))
				{
					sheet.Cells[13, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75085"))
				{
					sheet.Cells[14, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75086"))
				{
					sheet.Cells[15, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75087"))
				{
					sheet.Cells[16, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75094"))
				{
					sheet.Cells[17, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75089"))
				{
					sheet.Cells[18, 2].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75090"))
				{
					sheet.Cells[7, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75095"))
				{
					sheet.Cells[8, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75092"))
				{
					sheet.Cells[9, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75088"))
				{
					sheet.Cells[10, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75093"))
				{
					sheet.Cells[11, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75095"))
				{
					sheet.Cells[12, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75096"))
				{
					sheet.Cells[13, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75097"))
				{
					sheet.Cells[14, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75080"))
				{
					sheet.Cells[15, 5].Value =  cellvalue;
					cellvalue2 = cellvalue2 + cellvalue;
				}
			}
			if(cellvalue1!=0)
                sheet.Cells[16, 5].Value = cellvalue1;
			
			if(cellvalue2==0)
			{
				sheet.Cells[5 ,1].Value = "No data found";
				for(int i = 24; i<82;i++)
					sheet.Cells.set_RowHeight(i,0);
			}
		}

		
		
		//get each agency name
		private string GetPage(string locationId, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT ST.REGIONID,ST.SHORTNAME STATE,ST.STATEID $IA$ FROM ( 
				SELECT AGENCYID FROM TAgency_Program_FormWhen $ST$) 
				M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
				INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
				INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				 $LOCATION$ $GROUP$ order by ST.REGIONID,ST.STATEID $MA$");	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			if (Convert.ToInt64(locationId)> 100)
			{
				sql.Replace("$LOCATION$","where TA.AGENCYID = " + "'" + locationId + "'");
				sql.Replace("$IA$",",TA.AgencyId, TA.NAME");
				sql.Replace("$GROUP$","");
				sql.Replace("$MA$",",M.AGENCYID");
				sql.Replace("$ST$","where FormId = '759' AND PROGRAMID = 'SNAP-ED'");
			}
			else if (Convert.ToInt64(locationId)> 0)
			{
				sql.Replace("$LOCATION$","where ST.STATEID = " + locationId.ToString()); 
				sql.Replace("$IA$",",TA.AgencyId, TA.NAME");
				sql.Replace("$GROUP$","");
				sql.Replace("$MA$",",M.AGENCYID");
				sql.Replace("$ST$","where FormId = '759' AND PROGRAMID = 'SNAP-ED'");
			}
			else if (Convert.ToInt64(locationId) == 0)
			{
				sql.Replace("$LOCATION$","where ST.STATEID< 57 and ST.stateid not in (14,3)"); 
				sql.Replace("$IA$"," ");
				sql.Replace("$GROUP$"," group by ST.REGIONID,ST.SHORTNAME,ST.STATEID");
				sql.Replace("$MA$","");
				sql.Replace("$ST$","");
			}
			else
			{
				sql.Replace("$LOCATION$","where ST.STATEID< 57 and st.stateid not in (14,3) and ST.REGIONID = " + locationId.ToString()); 
				sql.Replace("$IA$"," ");
				sql.Replace("$GROUP$"," group by ST.REGIONID,ST.SHORTNAME,ST.STATEID");
				sql.Replace("$MA$","");
				sql.Replace("$ST$","");
			}
			
			return sql.ToString(); 
		} 

		
		
		//get agency data
		private string GetIAData(string locationId) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT ElementId, CellValue, Agencyid FROM S1..TMeasure075 WHERE Fiscalyear = $CY$ and $LOCATION$ order by AgencyId, ElementId");	
			
			sql.Replace("$CY$", cy.ToString()); 
			
			if (Convert.ToInt64(locationId)> 100)
				sql.Replace("$LOCATION$","AGENCYID = " + "'" + locationId + "'");
			else 
				sql.Replace("$LOCATION$","STATEID = " + locationId.ToString()); 
			
			return sql.ToString(); 
		} 

		
		
		//get ST data
		private string GetSTData(string locationId) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT ElementId, sum(CellValue) CellVaule,StateId,RegionId FROM S1..TMeasure075 WHERE Fiscalyear = $CY$ and $LOCATION$ group by RegionId, StateId, ElementId order by RegionId, StateId, ElementId
				");	
			
			sql.Replace("$CY$", cy.ToString()); 

				
			if (Convert.ToInt64(locationId)> 0)
				sql.Replace("$LOCATION$","STATEID = " + locationId.ToString());
			else if (Convert.ToInt64(locationId) == 0)
				sql.Replace("$LOCATION$"," "); 
			else
				sql.Replace("$LOCATION$","REGIONID = " + locationId.ToString()); 
			
			return sql.ToString(); 
		} 
		

		
		//get RE data
		private string GetREData(string locationId) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT ElementId, sum(CellValue) CellValue $RegionId1$ FROM S1..TMeasure075 WHERE Fiscalyear = $CY$ $LOCATION$ group by $RegionId$ ElementId order by $RegionId$ ElementId
				");	
			
			sql.Replace("$CY$", cy.ToString()); 
			
			if (Convert.ToInt64(locationId) == 0)
			{
				sql.Replace("$LOCATION$"," "); 
				sql.Replace("$RegionId$"," "); 
				sql.Replace("$RegionId1$"," "); 
			}
			else
			{
				sql.Replace("$LOCATION$","and REGIONID = " + locationId.ToString()); 
				sql.Replace("$RegionId$","REGIONID,"); 
				sql.Replace("$RegionId1$",",REGIONID"); 
			}
			
			return sql.ToString(); 
		} 
		
	
		
		private SAWorksheet createOneSheet() 
		{
			sheetNumber++; 
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;
			sheet.Cells[1,6].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,6].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			sheet.Cells[4,2].Value = "Fiscal Year " + cy;
				
			return sheet; 
		}
	
		
		//get cyMonth
		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			cy = (string)timeIn[0];	//phisical year	 
			cyMonth = Convert.ToInt32(cy + "09");	
		}


		protected override void GetLocationList() 
		{
			
		}

	}
}
