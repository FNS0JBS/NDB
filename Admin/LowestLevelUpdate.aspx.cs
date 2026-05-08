using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;


using Ndb8.Business;
using Ndb8.Common;
using Ndb8.DataAccess;
using Ndb8.Web.Ndb;

using System.Data.SqlClient;


namespace Ndb8.Web.Admin 
{
	/// <summary>
	/// Summary description for LowestLevelUpdate.
	/// </summary>
	public partial class LowestLevelUpdate :  NdbPageBase 
	{
		protected string dataHTML;

		protected string locationId;
		protected string[] timeArray;
		protected string[] elementArray;
		
		protected DataSet ds = new DataSet();


	
		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) 
			{
				if ( !IsPostBack){
					Session["lowestLevelDataSet"] = null;
					updateDataGrid();
				}
			}
		}

		private void getLocation() 
		{
			try
			{
				string[] locations = (Session["LocationIn"].ToString()).Split(new Char[] {','});
				locationId = locations[0];
				Session["LowestLevelAgency"]=locationId;
				DataSet ds = (new Lookup()).GetAgencyInfo(locationId);
				lblAgency.Text = locationId + " " + ds.Tables[0].Rows[0][0].ToString();
			}
			catch
			{
				lblGrid.ForeColor = Color.Red;
				lblGrid.Text="Session Expired. Please go back to Select Element page again.";
			}
		}

	
		private void getTimeArray() 
		{
			//string[] timePoints;
			try
			{
				timeArray = (Session["TimeIn"].ToString()).Split(new Char[] {','});
				lblGrid.Text = (Session["TimeIn"].ToString());
				//timePoints = (Session["TimeIn"].ToString()).Split(new Char[] {','});
			}
			catch
			{
				lblGrid.ForeColor = Color.Red;
				lblGrid.Text="Session Expired. Please go back to Select Element page again.";
				return;
			}
	/*		string tmpStr="";
			
			if (timePoints.Length < 3)
				tmpStr = Session["TimeIn"].ToString();
			else{
				int end = ( Convert.ToInt32(timePoints[0]) > Convert.ToInt32(timePoints[1]))?  Convert.ToInt32(timePoints[0]): Convert.ToInt32(timePoints[1]);
				int i = ( Convert.ToInt32(timePoints[0]) > Convert.ToInt32(timePoints[1]))?  Convert.ToInt32(timePoints[1]): Convert.ToInt32(timePoints[0]);
				while ( i<= end)
				{
					tmpStr += i.ToString() + ",";
					i++;
					if ((i %100) == 13)
						i = i + 100 - 12;
				}
			}

			timeArray = tmpStr.Split(new Char[] {','});
			lblGrid.Text = tmpStr; */
		}


	
		private string getSelectSql()
		{
			if (Session["LowestLevelSQL"] == null)
			{
				getLocation();
				getTimeArray();

				StringBuilder sql = new StringBuilder(@" 
				SELECT E.Id, E.ElementId, E.Element, ISNULL(E.ProgramId,ISNULL(M.ProgramId,M1.ProgramId) ) ProgramId $SELECTCOL$
				FROM  ( SELECT DISTINCT E.Id, E.ElementId, E.ElementPartition, P.ProgramId , EEC.Description Element , CYMonth        
						FROM FSplitElement('$ELEMENTS$') E 
							INNER JOIN TElement_ElementCategory EEC ON E.ElementId = EEC.ElementId  AND EEC.ElementCategoryId = (SELECT MAX(ElementCategoryId ) FROM TElement_ElementCategory WHERE ElementId = EEC.ElementId)
							LEFT OUTER JOIN TElementException EE ON E.ElementId= EE.ElementId 
							LEFT OUTER JOIN TProgram_Form_FormCell PFC ON E.ElementId= PFC.ElementId  
							LEFT JOIN TProgram P ON PFC.ProgramId = P.ProgramId  
							LEFT JOIN TBenefit B ON P.BenefitId = B.BenefitId  
							INNER JOIN TCYMonth T ON T.CYMonth BETWEEN $CYSTART$ AND $CYEND$
						--WHERE E.ProgramGroupType= '' OR (E.ProgramGroup = P.ProgramId OR E.ProgramGroup=B.BenefitId) 
						WHERE   (E.ProgramGroupType= '' AND (EE.ProgramId IS NULL OR EE.ProgramId = PFC.ProgramId))  OR (E.ProgramGroup = P.ProgramId OR E.ProgramGroup=B.BenefitId)
					) E 
					LEFT OUTER JOIN ( $COMBINE$ )
					M  ON E.ElementId = M.ElementId AND (E.ProgramId = '' OR E.ProgramId IS NULL OR E.ProgramId=M.ProgramId) AND M.CYMonth = E.CYMonth
					LEFT OUTER JOIN P1..TLowestLevelUpdate M1 ON E.ElementId = M1.ElementId AND (E.ProgramId = '' OR E.ProgramId IS NULL OR E.ProgramId=M1.ProgramId) AND M1.AgencyId=$LOCATIONID$ AND M1.CYMonth = E.CYMonth
				WHERE  M.CYMONTH IS NULL OR M1.CYMONTH IS NULL OR M1.CYMONTH= M.CYMONTH
				GROUP BY E.Id, E.ElementId, E.Element, ISNULL(E.ProgramId,ISNULL(M.ProgramId,M1.ProgramId) )
	            ORDER BY E.Id
			");
                //Blind SQL Injection
                string el = Session["ElementList"].ToString();
                if (el.Contains("'"))
                    el = "";
                sql.Replace("$ELEMENTS$", el);
                //sql.Replace("$ELEMENTS$", Session["ElementList"].ToString());
                sql.Replace("$SELECTCOL$", getSelectTime());
				sql.Replace("$COMBINE$", getAllMeasure());
				sql.Replace("$LOCATIONID$", locationId);
				sql.Replace("$CYEND$", timeArray[timeArray.Length-2]);
				sql.Replace("$CYSTART$", timeArray[0]);
				
				Session["LowestLevelSQL"]=sql.ToString();
			}

			return Session["LowestLevelSQL"].ToString();
		}


		private void getDataSet()
		{
			if ( Session["lowestLevelDataSet"] == null)
			{
				ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getSelectSql());
				Session["lowestLevelDataSet"] = ds;
			}
			else
				ds = (DataSet) Session["lowestLevelDataSet"];
		}


		private void buildDataGrid()
		{
			int columnCount = ds.Tables[0].Columns.Count ;
			for ( int i = 0; i< (columnCount-4)/2; i++)
			{
				BoundColumn dataCol = new BoundColumn();
				dataCol.DataField = ds.Tables[0].Columns[4+2*i].ColumnName;
				dataCol.HeaderText =  ds.Tables[0].Columns[4+2*i].ColumnName.Replace("t_", "");
				dgData.Columns.Add(dataCol);

				BoundColumn flagCol = new BoundColumn();
				flagCol.DataField = ds.Tables[0].Columns[5+2*i].ColumnName;
				flagCol.ReadOnly = true;
				dgData.Columns.Add(flagCol);
			}
		}
	

		private void updateDataGrid()
		{
			getDataSet();
			dgData.DataSource = ds.Tables[0];
			dgData.DataBind();
			updateFlagColumn();
		}

		private void updateFlagColumn()
		{
			for (int i = 0; i< dgData.Items.Count; i++)
			{
				DataGridItem itm = dgData.Items[i];
				for ( int j =1 ; j <= (itm.Cells.Count -3)/2; j++)
				{
					string flag = itm.Cells[2*j+3].Text;
					itm.Cells[2*j+3].Text= "*";
					switch (flag) 
					{
						case "P":
							itm.Cells[2*j+3].ForeColor = Color.Red ;
							break;
						case "SE":
							itm.Cells[2*j+3].ForeColor = Color.Orange  ;
							break;
						case "UE":
							itm.Cells[2*j+3].ForeColor = Color.LightGreen  ;
							break;
						case "SU":
							itm.Cells[2*j+3].ForeColor = Color.Blue  ;
							break;
						default:
							itm.Cells[2*j+3].Text= "";
							break;
					}
				}
			}
		}

	
		private  string getSelectTime()
		{
			string rt="";
			for ( int i = 0 ; i< timeArray.Length -1 ; i++)
			{
				StringBuilder sql = new StringBuilder(@" , ISNULL(CAST( SUM(CASE WHEN (M.CYMonth = $TIME$ OR M1.CYMonth=$TIME$) THEN ISNULL(M1.CellValue, M.CellValue) ELSE NULL END )AS VARCHAR(20)), '') t_$TIME$,
					CASE WHEN SUM(CASE WHEN M1.CYMonth=$TIME$ THEN 1 ELSE NULL END) <> 0 THEN 'P'
					WHEN SUM(CASE WHEN M.CYMonth=$TIME$ THEN (CAST(M.IsSystemEstimate AS INT) + CAST(M.IsUserEstimate AS INT)) ELSE NULL END) > 1 THEN 'SU'
					WHEN SUM(CASE WHEN M.CYMonth=$TIME$ THEN CAST(M.IsUserEstimate AS INT)ELSE NULL END) > 0  THEN 'UE'
					WHEN SUM(CASE WHEN M.CYMonth=$TIME$ THEN CAST(M.IsSystemEstimate AS INT)ELSE NULL END) > 0  THEN 'SE'
					ELSE NULL END t_$TIME$_flag 
				"); 
				rt += sql.Replace("$TIME$", timeArray[i]).ToString();
			}
			return rt;
		}


		private string  getAllMeasure()
		{
			StringBuilder allElements = new StringBuilder(" SELECT * FROM FSplitElement('$ELEMENTS$')");
			allElements.Replace("$ELEMENTS$", Session["ElementList"].ToString());
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, allElements.ToString());
			DataTable dt = ds.Tables[0];

			string rt="";
			foreach (DataRow dr in dt.Rows) 
			{
				StringBuilder sql = new StringBuilder(@"UNION SELECT * FROM S2..TMeasure$PARTITION$ WHERE ElementId= $ELEMENTID$ AND AgencyId='$LOCATIONID$' AND CYMonth BETWEEN $CYSTART$ AND $CYEND$ "); 

				sql.Replace("$PARTITION$", Convert.ToInt32(dr["ElementPartition"].ToString()).ToString("000"));
				sql.Replace("$ELEMENTID$", dr["ElementId"].ToString());

				rt+=sql.ToString();
			}
			
			return rt.Remove(0,5);

		}


		private void dgData_Edit(object sender, System.Web.UI.WebControls.DataGridCommandEventArgs  e ) 
		{
			dgData.EditItemIndex = e.Item.ItemIndex;
			updateDataGrid();
			// set null value textbox invisible
			for ( int i = 1; i <= (e.Item.Cells.Count -3)/2; i++)
			{
				TextBox editText = (TextBox)dgData.Items[dgData.EditItemIndex].Cells[2*i+2].Controls[0];
				string CellValue = editText.Text;
				//if (CellValue.Length == 0 )
					//editText.Visible  = false;
			}
			lblGrid.ForeColor = Color.Black ;
			lblGrid.Text = "You are editing element " + e.Item.Cells[1].Text + " program " + e.Item.Cells[3].Text ;
		}


		private void dgData_Update(object sender, System.Web.UI.WebControls.DataGridCommandEventArgs  e ) 
		{
			string AgencyId = (string) Session["LowestLevelAgency"];
			string ProgramId = (e.Item.Cells[3].Text.Equals("&nbsp;") == true)?"":e.Item.Cells[3].Text;
			string ElementId = e.Item.Cells[1].Text;
		

			string executeSql= "";
			for ( int i = 1; i <= (e.Item.Cells.Count -3)/2; i++)
			{
				string CYMonth = dgData.Columns[2*i+2].HeaderText;
				string IsSystemEstimate = ds.Tables[0].Rows[dgData.EditItemIndex][2*i+3].ToString();
				if ( IsSystemEstimate.Equals("SE") || IsSystemEstimate.Equals("SU"))
					IsSystemEstimate = "1";
				else
					IsSystemEstimate = "0";


				TextBox editText = (TextBox)e.Item.Cells[2*i+2].Controls[0];
				string CellValue = editText.Text;
				if (CellValue.Length > 0 && !IsData(CellValue))
				{
					lblGrid.ForeColor = Color.Red;
					lblGrid.Text="Input invalid!";
					return;
				}
				if (CellValue.Length > 0 && !IsSameAsBefore(CellValue, i))
					executeSql += updateOneCell(ElementId, AgencyId, ProgramId, CYMonth, CellValue, IsSystemEstimate) + "  " ;

				if (CellValue.Length==0 && !IsEmptyBefore(i))
					executeSql += updateOneCell(ElementId, AgencyId, ProgramId, CYMonth, "0", IsSystemEstimate) + "  " ;

			}
			
			if ( executeSql.Length > 0)
			{
				executeSql = "BEGIN TRAN LOWTRAN " + executeSql + "   COMMIT TRAN LOWTRAN ";
				SqlAccess.ExecuteNonQuery (NdbConfiguration.ConnectionString, CommandType.Text, executeSql);
				lblGrid.ForeColor = Color.Black ;
				lblGrid.Text = "Update Succeeded!";
				Session["lowestLevelDataSet"] = null;
			}
		   dgData.EditItemIndex = -1;
		   updateDataGrid();
		}


		private void dgData_Cancel(object sender, System.Web.UI.WebControls.DataGridCommandEventArgs  e ) 
		{
			dgData.EditItemIndex = -1;
			updateDataGrid();
			lblGrid.Text = "" ;
		}


		private string updateOneCell(string ElementId, string AgencyId, string ProgramId, string CYMonth, string CellValue, string IsSystemEstimate)
		{
			StringBuilder sql = new StringBuilder(@"
					IF (SELECT COUNT(*) FROM P1..TLowestLevelUpdate WHERE ElementId=$ELEMENTID$ AND AgencyId = '$AGENCYID$' AND ProgramId='$PROGRAMID$' AND CYMonth=$CYMONTH$ ) > 0
						UPDATE P1..TLowestLevelUpdate
							SET CellValue=$CELLVALUE$, IsUserEstimate=1, UpdateDateTime = d2i.dbo.FGetEasternTime(), LastUpdateUserId = '$USER$'
							WHERE ElementId=$ELEMENTID$ AND AgencyId = '$AGENCYID$' AND ProgramId='$PROGRAMID$' AND CYMonth=$CYMONTH$
					ELSE
						INSERT INTO P1..TLowestLevelUpdate
						SELECT E.ElementId, A.AgencyId, T.CYMonth, '$PROGRAMID$' ProgramId, CHAR(0) LookUpId, $CELLVALUE$ CellValue, 0 SubmissionId, 0 RevisionWeight, E.AggregateMethod, T.IsA9 IsA9, T.IsS10 IsS10, T.FiscalYear,
       							T.FiscalQuarter, T.FiscalMonth, T.CalendarMonth, S.StateId, S.RegionId, $FLAG$ IsSystemEstimate, 1 IsUserEstimate, (CASE WHEN E.ElementId = '60001' THEN 1 ELSE 0 END )IsBlend, 0 IsCalc, d2i.dbo.FGetEasternTime() UpdateDateTime, '$USER$' LastUpdateUserId
						FROM  TElement E , TAgency A, TState S, TCYMonth T
						WHERE  E.ElementId = $ELEMENTID$ AND T.CYMonth=$CYMONTH$ AND A.AgencyId= '$AGENCYID$' AND A.StateId = S.StateId   
			");
			sql.Replace("$ELEMENTID$", ElementId);
			sql.Replace("$AGENCYID$", AgencyId);
			sql.Replace("$PROGRAMID$",ProgramId);
			sql.Replace("$CYMONTH$", CYMonth);
			sql.Replace("$CELLVALUE$", CellValue);
			sql.Replace("$FLAG$", IsSystemEstimate);
			sql.Replace("$USER$", NdbUser.UserId);

			return sql.ToString();
		}


		private bool IsData(string sInput)
		{
			try
			{	double iData=Convert.ToDouble(sInput);
				return true;
			}
			catch{return false;}
		}

		private bool IsSameAsBefore(string CellValue, int pos)
		{
		    string originalValue = ds.Tables[0].Rows[dgData.EditItemIndex][2*pos+2].ToString();
			if (originalValue.Length == 0)
				return false;
			if (Convert.ToDouble(originalValue)==Convert.ToDouble(CellValue))
				return true;
			else
				return false;
		}

		private bool IsEmptyBefore(int pos) {
			string originalValue = ds.Tables[0].Rows[dgData.EditItemIndex][2*pos+2].ToString();
			if (originalValue.Length == 0)
				return true;
			else 
				return false;
		}
	#region Web Form Designer generated code
		override protected void OnInit(EventArgs e)
		{
			//
			// CODEGEN: This call is required by the ASP.NET Web Form Designer.
			//
			InitializeComponent();
			base.OnInit(e);
			getDataSet();
			buildDataGrid();

		}
		
		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent()
		{    
			this.dgData.EditCommand += new System.Web.UI.WebControls.DataGridCommandEventHandler(this.dgData_Edit);
			this.dgData.UpdateCommand += new System.Web.UI.WebControls.DataGridCommandEventHandler(this.dgData_Update);
			this.dgData.CancelCommand += new System.Web.UI.WebControls.DataGridCommandEventHandler(this.dgData_Cancel);
			
		}
		#endregion
	}
}
