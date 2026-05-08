/*
 * UpdateDB
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Admin/UpdateDB.aspx.cs 1     6/03/13 2:01p Jshi $
 */

using System;
using System.Collections;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Data.SqlClient;
using System.IO;
using System.Text;

using Ndb8.Web;
using Ndb8.Business;
using Ndb8.Common;
using Ndb8.DataAccess;

namespace Ndb8.Web.Admin
{
	/// <summary>
	/// Summary description for UpdateDB.
	/// </summary>
	public partial class UpdateDB : PageBase {


		Lookup lookup = new Lookup();
		protected System.Web.UI.WebControls.CheckBox chk_Gate;
        protected System.Web.UI.WebControls.CheckBox chk_GateSNAP;

		ArrayList gates;

		protected void Page_Load(object sender, System.EventArgs e) {
			if (IsSignIn) {
				if (!IsPostBack){ 
					LoadGates();
					UpdateScreen();
				}
			}
		}

		#region Web Form Designer generated code
		override protected void OnInit(EventArgs e) {
			InitializeComponent();
			base.OnInit(e);
		}
		
		private void InitializeComponent() {    

		}
		#endregion

		protected void ButtonProcess_Click(object sender, System.EventArgs e) {
			string sql = GetGatesUpdateSql();
			SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			Session["gates"] = null;
			Response.Redirect("Message.aspx?ShowQueue=N&RefId=0");

		}

		protected void ButtonCancel_Click(object sender, System.EventArgs e) {
			string sql = GetGatesUpdateSql();
			Session["gates"] = null;
			Response.Redirect("../Common/MenuList.aspx?m=211");
		}


		protected void UpdateScreen(){
			int gateNumber = gates.Count;
			for (int i =0; i< gateNumber;i++){
				DisplayObj oneGate = (DisplayObj)gates[i];
				PlaceHolder gateCol = GetGatePlaceHolder(oneGate.GroupNumber);
				if (oneGate.IsVisible) {
					gateCol.Controls.Add(new LiteralControl("<tr><td>"));
					gateCol.Controls.Add(GetCheckBox(oneGate));
					gateCol.Controls.Add(new LiteralControl("</td></tr>"));
				}
				
			}
		}


		protected void LoadGates(){
			gates = new ArrayList();
			LoadGatesFromDatabase();
			Session["gates"] = gates;
		}


		protected void LoadGatesFromDatabase(){

			DataTable dtGates = lookup.GetGateList().Tables[0];
			int gateCount =dtGates.Rows.Count;
			for (int i = 0; i< gateCount; i++){
				DataRow oneGate= dtGates.Rows[i];
				if (!((oneGate[0].ToString() == "CN") && (oneGate[1].ToString() == "269SAE")) &&
					!((oneGate[0].ToString() == "CN") && (oneGate[1].ToString() == "777")) &&
					!((oneGate[0].ToString() == "CN") && (oneGate[1].ToString() == "777SAE")) &&
					!((oneGate[0].ToString() == "SFMNP") && (oneGate[1].ToString() == "683A"))&&
					!((oneGate[0].ToString() == "CN-FFVP") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "CN-FSMI") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "CN-TN") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "CSFP") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "FDPIR") && (oneGate[1].ToString() == "425"))&&
                    !((oneGate[0].ToString() == "FDPIR-NET") && (oneGate[1].ToString() == "425")) &&
					!((oneGate[0].ToString() == "FDPNE") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "SNAP-OR") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "SNAP-PART") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-BFPC") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-EBT") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-INF") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-INF.SAM") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-S2S") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-SAM") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-SPG.CONC") && (oneGate[1].ToString() == "425"))&&
					!((oneGate[0].ToString() == "WIC-SPG.FULL") && (oneGate[1].ToString() == "425")) &&
                    !((oneGate[0].ToString() == "SNAP") && (oneGate[1].ToString() == "778")) &&
                    !((oneGate[0].ToString() == "SNAP") && (oneGate[1].ToString() == "292")) &&
                    !((oneGate[0].ToString() == "SNAP") && (oneGate[1].ToString() == "366BQ")) &&
                    !((oneGate[0].ToString() == "FD-D") && (oneGate[1].ToString() == "292")) &&
                    !((oneGate[0].ToString() == "WIC-FMNP") && (oneGate[1].ToString() == "683")) &&
                    !((oneGate[0].ToString() == "WIC-FMNP") && (oneGate[1].ToString() == "683B"))  
                    
					)
					
				{
					gates.Add(new DisplayObj(oneGate["MainProgramId"].ToString(), oneGate["FormId"].ToString(), 
						Convert.ToInt32(oneGate["GroupNumber"].ToString()),
						Convert.ToBoolean(oneGate["IsClosed"].ToString()), 
						Convert.ToBoolean(oneGate["loadNow"].ToString()))
						);
				}
			}
		}


		protected PlaceHolder GetGatePlaceHolder(int groupNumber){
			if (groupNumber < 50) return gatesCol1;
			if (groupNumber < 100 ) return gatesCol2;
            if (groupNumber < 150) return gatesCol3;
            if (groupNumber < 200) return gatesCol4;    //CR 2616
            return gatesCol5;
		}


		private CheckBox GetCheckBox(DisplayObj gate) {
			CheckBox checkBox = new CheckBox();
			checkBox.ID = gate.GetGateId();
			checkBox.Text = gate.Display;
			checkBox.Checked = gate.IsClosed;

			SpecialGateHandling(ref checkBox, gate);

			return checkBox;
		}


		private void SpecialGateHandling(ref CheckBox checkBox, DisplayObj gate){
			switch (checkBox.ID.ToUpper().Replace(":","-")){
                //case "GATE_SNAP-388A":
                //    checkBox.Attributes["onClick"] = "return crossCheck('Gate_SNAP:388A','Gate_SNAP:366B');";
                //    break;
				case "GATE_SNAP-366B":
                    //checkBox.Attributes["onClick"] = "return crossCheck('Gate_SNAP:366B','Gate_SNAP:388A');";
                    checkBox.Text = checkBox.Text + "A/366BQ";
					break;
				case  "GATE_SFMNP-269S":
					checkBox.Text = checkBox.Text + "/683A";
					break;
				case  "GATE_CN-269CN":
					checkBox.Text = checkBox.Text + "/269SAE/777/777SAE";
					break;
				case "GATE_SNAP-269FS":
                    checkBox.Text = checkBox.Text + "/425(778/778A)";
					break;
                case "GATE_SNAP-292B":
                    checkBox.Text = checkBox.Text + "/292";
                    break;
                case "GATE_FD-D-292A":
                    checkBox.Text = checkBox.Text + "/292";
                    break;
				case  "GATE_CN-FFVP-269S":
				case  "GATE_CN-FSMI-269S":
				case  "GATE_CN-TN-269S":
				case  "GATE_CSFP-269S":
				case  "GATE_FDPIR-269L":
				case  "GATE_FDPIR-NET-269S":
				case  "GATE_FDPNE-269S":
				case  "GATE_SNAP-OR-269S":
				case  "GATE_SNAP-PART-269S":
				case  "GATE_WIC-BFPC-269S":
				case  "GATE_WIC-EBT-269S":
				case  "GATE_WIC-INF-269S":
				case  "GATE_WIC-INF.SAM-269S":
				case  "GATE_WIC-S2S-269S":
				case  "GATE_WIC-SAM-269S":
				case  "GATE_WIC-SPG.CONC-269S":
				case  "GATE_WIC-SPG.FULL-269S":
					checkBox.Text = checkBox.Text + "/425";
					break;
                case "GATE_SNAP-TERR-778PR":
                    checkBox.Text = "SNAP-TERR 425(778PR)";
                    break;
                case "GATE_WIC-FMNP-203":
                    checkBox.Text = checkBox.Text + "/683/683B";
                    break;
				default:
					break;
			}


		}


		protected string  GetGatesUpdateSql(){

			StringBuilder sqlGateUpdate = new StringBuilder("BEGIN TRAN T1 \n");
			NameValueCollection form = Request.Form;

			
			gates = (ArrayList) Session["gates"];
			int gatesCount = gates.Count;
			for ( int i = 0; i < gatesCount; i++){
				DisplayObj oneGate = (DisplayObj) gates[i];
				int closeFlag = (form[oneGate.GetGateId()] == null)?0:1;
				sqlGateUpdate.Append( GetOneGateSql(oneGate, closeFlag));
			}
			
			sqlGateUpdate.Append(" COMMIT TRAN T1");
			return sqlGateUpdate.ToString();
		}

		protected string GetOneGateSql(DisplayObj oneGate, int isClosed){

			string sql = @" UPDATE TGate SET IsClosed = " + isClosed.ToString() + ", LastUpdateUserId = '" + NdbUser.UserId 
						+ "' , UpdateDateTime = d2i.dbo.FGetEasternTime() " + " WHERE MainProgramId = '" + 
						oneGate.ProgramId + "' AND FormId = '" + oneGate.FormId + "' AND IsClosed <> " + isClosed.ToString() + "\n";

			if((oneGate.FormId.ToUpper()=="269FS") && (oneGate.ProgramId.ToUpper()=="SNAP")) 
			{

				sql = sql.Replace("FormId = '269FS'", "FormId IN ('269FS', '778')");

			}
			if (oneGate.FormId.ToUpper() == "269CN")	sql = sql.Replace("FormId = '269CN'", "FormId IN ('269CN', '269SAE', '777', '777SAE')");
			if (oneGate.FormId.ToUpper() == "269S" && oneGate.ProgramId.ToUpper()=="SFMNP")	    sql = sql.Replace("FormId = '269S'", "FormId IN ('269S', '683A')");
            if (oneGate.FormId.ToUpper() == "292B" && oneGate.ProgramId.ToUpper() == "SNAP") sql = sql.Replace("FormId = '292B'", "FormId IN ('292B', '292')");
            if (oneGate.FormId.ToUpper() == "292A" && oneGate.ProgramId.ToUpper() == "FD-D") sql = sql.Replace("FormId = '292A'", "FormId IN ('292A', '292')");
			if (oneGate.FormId.ToUpper() == "269S" && (oneGate.ProgramId.ToUpper()=="CN-FFVP"||
				oneGate.ProgramId.ToUpper()=="CN-FSMI"||
				oneGate.ProgramId.ToUpper()=="CN-TN"||
				oneGate.ProgramId.ToUpper()=="CSFP"||
				oneGate.ProgramId.ToUpper()=="FDPIR"||
				oneGate.ProgramId.ToUpper()=="FDPIR-NET"||
				oneGate.ProgramId.ToUpper()=="FDPNE"||
				oneGate.ProgramId.ToUpper()=="SNAP-OR"||
				oneGate.ProgramId.ToUpper()=="SNAP-PART"||
				oneGate.ProgramId.ToUpper()=="WIC-BFPC"||
				oneGate.ProgramId.ToUpper()=="WIC-EBT"||
				oneGate.ProgramId.ToUpper()=="WIC-INF"||
				oneGate.ProgramId.ToUpper()=="WIC-INF.SAM"||
				oneGate.ProgramId.ToUpper()=="WIC-S2S"||
				oneGate.ProgramId.ToUpper()=="WIC-SAM"||
				oneGate.ProgramId.ToUpper()=="WIC-SPG.CONC"||
				oneGate.ProgramId.ToUpper()=="WIC-SPG.FULL"))	    
				sql = sql.Replace("FormId = '269S'", "FormId IN ('269S', '425')");
            if ((oneGate.FormId.ToUpper() == "203") && (oneGate.ProgramId.ToUpper() == "WIC-FMNP"))
            {
                sql = sql.Replace("FormId = '203'", "FormId IN ('203', '683', '683B')");
            }
            if (oneGate.FormId.ToUpper() == "366B" && oneGate.ProgramId.ToUpper() == "SNAP") 
                sql = sql.Replace("FormId = '366B'", "FormId IN ('366B', '366BQ')");
            if (oneGate.FormId.ToUpper() == "269L" && oneGate.ProgramId.ToUpper() == "FDPIR")
                sql = sql.Replace("FormId = '269L'", "FormId IN ('269L', '425')");

            return sql;
		}
	}
	
	public class DisplayObj {
		public DisplayObj (string programId, string formId, int groupNumber, bool isClosed, bool loadNow) {
			this.programId = programId;
			this.formId = formId;
			this.groupNumber = groupNumber;
			this.isClosed = isClosed;
			this.loadNow = loadNow;
			this.isVisible=true;
			this.gateDisplay = programId + " " + formId;
		}
		public string ProgramId {get {return programId;}}
		public string FormId {get {return formId;}}
		public int GroupNumber {get {return groupNumber;}}
		public bool IsClosed {get {return isClosed;} set {isClosed = value;}}
		public bool LoadNow {get {return loadNow;} set {loadNow = value;}}
		public bool IsVisible {get {return isVisible;} set {isVisible = value;}}
		public string Display {get {return gateDisplay;} set {gateDisplay = value;}}
		public string GetGateId() {return "Gate_" + programId + ":" + formId;}

		private string programId;
		private string formId;
		private int groupNumber;
		private bool isClosed;
		private bool loadNow;
		private bool isVisible;
		private string gateDisplay;
		
	}
}
