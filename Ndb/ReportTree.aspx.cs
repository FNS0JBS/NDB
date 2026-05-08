using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;

using Ndb8.Business;
using Ndb8.Common;
using Ndb8.DataAccess ;

namespace Ndb8.Web.Ndb {
	/// <summary>
	/// Summary description for reportTree.
	/// </summary>
	public partial class ReportTree : PageBase {

		HttpContext context = HttpContext.Current;

		Lookup ui = new Lookup();
		private const string CACHE_LOCATIONTREE = "locationTree";
		private const string CACHE_TIMETREE = "timeTree";
		private const string CACHE_ELEMENTTREE_PROGRAM = "elementTreeProgram";
		private const string CACHE_ELEMENTTREE_FORM = "elementTreeForm";

		private const string TREE_TARGET_TIME = "timeGroup";
		private const string TREE_TARGET_LOCATION = "locationGroup";
		private const string TREE_TARGET_ELEMENT = "elementGroup";
		private const string TREE_TARGET_PROGRAM = "programGroup";

		protected void Page_Load(object sender, System.EventArgs e) {

			string tree = Request["tree"] != null ? Request["tree"].ToString() : null;
			string id = Request["id"] != null ? Request["id"].ToString() : null;
			string tt = Request["time"] != null ? Request["time"].ToString() : null;
			string parent = Request["parent"] != null ? Request["parent"].ToString() : null;
			string program = Request["program"] != null ? Request["id"].ToString() : null;
			if (tree != null && id != null) {
                
                if (  Session["databaseName"]==null)
                    if (Request.QueryString["db"] != null)
                       Session["databaseName"] = Request.QueryString["db"].ToUpper();
                                      
				if(id.Length>=2 && (id.Substring(0, 2)=="27"||id.Substring(0, 2)=="30"||id.Substring(0, 2)=="32")) //special handling for 269FS/778, 388, 46
					Response.Write(LoadTree(tree, id, tt, parent));
				else
					Response.Write(LoadTree(tree, id, tt));
			}

		}

		#region Web Form Designer generated code
		override protected void OnInit(EventArgs e) {
			//
			// CODEGEN: This call is required by the ASP.NET Web Form Designer.
			//
			InitializeComponent();
			base.OnInit(e);
		}
		
		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent() {    
		}
		#endregion

		private string LoadTree(string tree, string id, string tt) {
		string cacheName = tree + id;
		//	if (context.Cache[cacheName] == null) {

				StringBuilder s = new StringBuilder();
				s.Append("<html><body><script type=\"text/javascript\">\n");

				switch (tree.ToUpper()) {
					case "TREELOCATION" :
						s.Append(LoadLocationTree(id));
						break;
					case "TREETIME" :
						break;
					case "TREEELEMENT" :
						s.Append(LoadElementTree(id, tt));
						break;
					case "TREEDEFINITION" :
						s.Append(LoadDefinitionTree(id));
						break;

					//Comment this line 
					//Commented by SZheng 
					//case "TREELOWESTELEMENT" :
					//	s.Append(LoadLowestLevelElementTree(id));
					//	break;
					case "TREELOWESTELEMENT" :
						s.Append(LoadLowestLevelElementTree(id,false));
						break;
					case "TREEPIDB" :
						s.Append(LoadLowestLevelElementTree(id,true));
						break;

					default :
						break;;
				}

				s.Append("parent.activeTree.drawTree();\n");
				s.Append("</script></body></html>");

					context.Cache[cacheName] = s.ToString();
		//	}

			//return (string)context.Cache[cacheName];
			return s.ToString(); // to allow the node's status to get update in Data Definition

		}

		private string LoadTree(string tree, string id, string tt, string parent) {
			string cacheName = tree + id;
			//	if (context.Cache[cacheName] == null) {

			StringBuilder s = new StringBuilder();
			s.Append("<html><body><script type=\"text/javascript\">\n");

			switch (tree.ToUpper()) {
				case "TREELOCATION" :
					s.Append(LoadLocationTree(id));
					break;
				case "TREETIME" :
					break;
				case "TREEELEMENT" :
					s.Append(LoadElementTree(id, tt, parent));
					break;
				case "TREEDEFINITION" :
					s.Append(LoadDefinitionTree(id));
					break;

					//Comment this line 
					//Commented by SZheng 
					//case "TREELOWESTELEMENT" :
					//	s.Append(LoadLowestLevelElementTree(id));
					//	break;
				case "TREELOWESTELEMENT" :
					s.Append(LoadLowestLevelElementTree(id,false));
					break;
				case "TREEPIDB" :
					s.Append(LoadLowestLevelElementTree(id,true));
					break;

				default :
					break;;
			}

			s.Append("parent.activeTree.drawTree();\n");
			s.Append("</script></body></html>");

			context.Cache[cacheName] = s.ToString();
			//	}

			//return (string)context.Cache[cacheName];
			return s.ToString(); // to allow the node's status to get update in Data Definition

		}

		private string LoadLocationTree(string locationId) {
			StringBuilder s = new StringBuilder();

			DataSet ds;
			string urlParameter = (Request["r"] != null)?Request["r"].ToString().ToUpper():"";
			if (locationId.IndexOf("CSFPSUP") > 0)
				//				ds = ui.GetCSFPSUPCaseloadLocation(locationId.Replace("CSFPSUP", ""));	//CER 1487
				ds = ui.GetCSFPCaseloadLocationNew(locationId.Replace("CSFPSUP", ""), Request["selectYear"], "CSFP");	//CER 1487
			else if (locationId.IndexOf("CSFP") > 0)
				//				ds = ui.GetCSFPCaseloadLocation(locationId.Replace("CSFP", ""));	//CER 1487
				ds = ui.GetCSFPCaseloadLocationNew(locationId.Replace("CSFP", ""), Request["selectYear"], "CSFP");	//CER 1487
			else if (urlParameter.StartsWith("EARS") || urlParameter.StartsWith("NDBEARS")) //CR 2290
				ds = ui.GetEARSAgency(locationId);
			else
				ds = ui.GetLocation(locationId);
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) {

				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
				s.Append((dr["HasChildren"].ToString() == "1" ? "2" : "4") + ",");
				s.Append("0,"); //Open Or Closed
				s.Append("\"" + TREE_TARGET_LOCATION + "\","); //Url
				s.Append("\"" + dr["AgencyId"] + "\"");
				s.Append("));\n");

			}
			return s.ToString();
		}

		private string LoadElementTree(string elementId, string time) {
			StringBuilder s = new StringBuilder();
                           
			string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
			if (time.Length != 4 && time != "")
				if (time.Substring(4,2).Equals("10")||time.Substring(4,2).Equals("11")||time.Substring(4,2).Equals("12"))
					time = (Convert.ToInt32(time.Substring(0,4)) + 1).ToString();
				else
					time = time.Substring(0,4);
			DataSet ds = ui.GetElement(elementId, databaseName, time);
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) {

				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
				s.Append((dr["HasChildren"].ToString() == "1" ? "2" : "4") + ",");
				s.Append("0,"); //Open Or Closed
				s.Append(dr["IsSelectable"].ToString() == "1" ? "\"" + TREE_TARGET_ELEMENT + "\"," : "\"\","); //Url
				s.Append("\"" + dr["ElementId"] + "\",");
				s.Append("\"" + dr["Definition"] + "\"");
				s.Append("));\n");

				/*
				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
				s.Append((dr["IsSelectable"].ToString() == "False" ? "2" : "4") + ",");
				s.Append("0,"); //Open Or Closed
				s.Append(dr["IsSelectable"].ToString() == "True" ? "\"" + TREE_TARGET_ELEMENT + "\"," : "\"\","); //Url
				s.Append("\"" + dr["ElementId"] + "\"");
				s.Append("));\n");
				*/

			}
			return s.ToString();
		}

		private string LoadElementTree(string elementId, string time, string parent) {
			StringBuilder s = new StringBuilder();

			string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
			if (time.Length != 4 && time != "")
				if (time.Substring(4,2).Equals("10")||time.Substring(4,2).Equals("11")||time.Substring(4,2).Equals("12"))
					time = (Convert.ToInt32(time.Substring(0,4)) + 1).ToString();
				else
					time = time.Substring(0,4);
			DataSet ds = ui.GetElement(elementId, databaseName, time, parent);
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) {

				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
				s.Append((dr["HasChildren"].ToString() == "1" ? "2" : "4") + ",");
				s.Append("0,"); //Open Or Closed
				s.Append(dr["IsSelectable"].ToString() == "1" ? "\"" + TREE_TARGET_ELEMENT + "\"," : "\"\","); //Url
				s.Append("\"" + dr["ElementId"] + "\",");
				s.Append("\"" + dr["Definition"] + "\"");
				s.Append("));\n");

				/*
				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
				s.Append((dr["IsSelectable"].ToString() == "False" ? "2" : "4") + ",");
				s.Append("0,"); //Open Or Closed
				s.Append(dr["IsSelectable"].ToString() == "True" ? "\"" + TREE_TARGET_ELEMENT + "\"," : "\"\","); //Url
				s.Append("\"" + dr["ElementId"] + "\"");
				s.Append("));\n");
				*/

			}
			return s.ToString();
		}



		private string LoadDefinitionTree(string elementId) 
		{
			string sql = @"
				SELECT cast(EC.ElementCategoryId as varchar(15)) ElementId , CAST(ECR.ElementCategoryParent AS varchar(15)) ElementParent, EC.Description, '' Status,1 hasChildren, 0 IsSelectable
				FROM TElementCategory EC 
				INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
				WHERE ECR.ElementCategoryParent = @elementId

				UNION ALL

				SELECT CAST(EEC.ElementId as varchar(15)),CAST(EEC.ElementCategoryId AS varchar(15)) ElementParent,  EEC.Description, E.Status Status, 0 hasChildren, 1 IsSelectable
				FROM TElement_ElementCategory EEC INNER JOIN TElementDefinition E ON E.ElementId = EEC.ElementId
				WHERE EEC.ElementCategoryId = @elementId
				";

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10)};
			parms[0].Value = elementId;
			DataSet ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);

			StringBuilder s = new StringBuilder();
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) 
			{
				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
				s.Append((dr["HasChildren"].ToString() == "1" ? "2" : "4") + ",");
				s.Append("0,"); //Open Or Closed
				s.Append(dr["IsSelectable"].ToString() == "1" ? "\"" + TREE_TARGET_ELEMENT + "\"," : "\"\","); //Url
				s.Append("\"" + dr["ElementId"] + "\",");
				if ( dr["Status"].ToString() == "" )
					s.Append("\"1\"");
				else
					s.Append((dr["Status"].ToString() == "Complete" ? "3" : "2"));

				s.Append("));\n");
			}
			return s.ToString();
		}
       
        //Comment this function
		//Commented by SZheng 
//		private string LoadLowestLevelElementTree(string elementId) 
//		{
//			StringBuilder s = new StringBuilder();
//
//		//	string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
//			DataSet ds = ui.GetLowestLevelUpdateElement(elementId);
//			DataTable dt = ds.Tables[0];
//			foreach (DataRow dr in dt.Rows) 
//			{
//				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
//				s.Append((dr["HasChildren"].ToString() == "1" ? "2" : "4") + ",");
//				s.Append("0,"); //Open Or Closed
//				s.Append(dr["IsSelectable"].ToString() == "1" ? "\"" + TREE_TARGET_ELEMENT + "\"," : "\"\","); //Url
//				s.Append("\"" + dr["ElementId"] + "\",");
//				s.Append("\"\"");
//				s.Append("));\n");
//			}
//			return s.ToString();
//		}


	    //Redefine the function
		//Add by SZheng 
		private string LoadLowestLevelElementTree(string elementId, bool isPIDB) 
		{
			StringBuilder s = new StringBuilder();

			//	string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
			DataSet ds = ui.GetElementLLUPIDBTree(elementId, isPIDB);//ui.GetLowestLevelUpdateElement(elementId);
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) 
			{
				s.Append("parent.currentNode.appendNode(parent.getNewNode(\"" + dr["Description"] + "\", ");
				s.Append((dr["HasChildren"].ToString() == "1" ? "2" : "4") + ",");
				s.Append("0,"); //Open Or Closed
				s.Append(dr["IsSelectable"].ToString() == "1" ? "\"" + TREE_TARGET_ELEMENT + "\"," : "\"\","); //Url
				s.Append("\"" + dr["ElementId"] + "\",");
				s.Append("\"\"");
				s.Append("));\n");
			}
			return s.ToString();
		}
	}
}
