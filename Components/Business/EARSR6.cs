/*
 * EARSR6
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/EARSR6.cs 2     6/04/13 5:29p Jshi $
 * Cost Per Person Reached* by Type of Nutrition Education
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

namespace Ndb8.Business {

	public class NdbEARSR6: NdbReport 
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
			
		
		public NdbEARSR6() 
		{
			sheetNumber = 0;
		}


		public override SAExcelApplication GenerateWorkBook() 
		{
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/EARSR6.xlsx",false);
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
					for(int i = 15; i<33;i++)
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
						for(int i = 15; i<33;i++)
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
			decimal cellvalue3 = 0;
			decimal cellvalue4 = 0;
			decimal cellvalue5 = 0;

			foreach (DataRowView row in dv)	//loop for get data
			{
				string el = row[0].ToString();
				decimal cellvalue = Convert.ToDecimal(row[1]);
									
				
				if(el.Equals("75529")||el.Equals("75154")||el.Equals("75156")||el.Equals("75158")||el.Equals("75160")||el.Equals("75162")||el.Equals("75164")||el.Equals("75166"))
				{
					cellvalue1 = cellvalue1 + cellvalue;
				}
				if(el.Equals("75133"))
				{
					cellvalue2 = cellvalue2 + cellvalue;
				}
				if(el.Equals("75143"))
				{
					cellvalue3 = cellvalue3 + cellvalue;
				}
				if(el.Equals("75180"))
				{
					cellvalue4 = cellvalue;
				}
				if(el.Equals("75131"))
				{
					cellvalue5 = cellvalue5 + cellvalue;
				}
				
				
			}
			if(cellvalue1!=0)
                sheet.Cells[10,2].Value = cellvalue1;
			if(cellvalue2!=0)
				sheet.Cells[11,2].Value = cellvalue2;
			if((cellvalue1 + cellvalue2)!=0)
				sheet.Cells[12,2].Value = cellvalue1 + cellvalue2 ;
			if(cellvalue3!=0)
				sheet.Cells[11,3].Value = cellvalue3;
			if((cellvalue4 - cellvalue3)!=0)
				sheet.Cells[10,3].Value = cellvalue4 - cellvalue3;
			if(cellvalue2!=0)
			{
				sheet.Cells[11,5].Value = cellvalue5/cellvalue2;
				sheet.Cells[11,4].Value = cellvalue3/cellvalue2;
			}
			if(cellvalue1!=0)
				sheet.Cells[10,4].Value = (cellvalue4-cellvalue3)/cellvalue1;
			if(cellvalue4!=0)
				sheet.Cells[12,3].Value = cellvalue4;
			if((cellvalue1 + cellvalue2)!=0)
				sheet.Cells[12,4].Value = cellvalue4/(cellvalue1 + cellvalue2);
			
			if((cellvalue3==0&&cellvalue4==0)||(cellvalue1==0&&cellvalue2==0))
			{
				sheet.Cells[5 ,1].Value = "No data found";
				for(int i = 15; i<33;i++)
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
			sheet.Cells[1,5].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,5].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			sheet.Cells[3,2].Value = "Fiscal Year " + cy;
				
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
