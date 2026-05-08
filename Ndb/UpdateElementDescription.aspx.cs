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

using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;

namespace Ndb8.Web.Ndb 
{
	/// <summary>
	/// Summary description for UpdateElementDescription.
	/// </summary>
	public partial class UpdateElementDescription : NdbPageBase 
	{

		protected System.Web.UI.WebControls.Button ButtonReport;
		protected string elementTab, elementTree, elementGroup, elementHead, elementDefinition;

		HttpContext context = HttpContext.Current;

		private const string CACHE_DEFINITIONTREE = "treeDefinition";
		private const string TREE_TARGET_ELEMENT = "elementGroup";

		//CER 1439
		private const string CACHE_ELEMENTTREE = "elementTree";
		private const string CACHE_ELEMENTTREE_PROGRAM = "elementTreeProgram";
		private const string CACHE_ELEMENTTREE_FORM = "elementTreeForm";

		Lookup ui = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e) 
		{
			if (IsSignIn) 
			{
				if (!IsPostBack) 
				{
					string databaseName = (Request.QueryString["db"] == null) ? NdbConstant.DB_ANALYSIS : Request.QueryString["db"].ToUpper();
					string head1 = "<table cellspacing=0 cellpadding=0 width=100% bgcolor=#6699cc border=0><tr><td><img height=20 alt='left curve' src='../images/left_curve.gif' width=10></td><td align=middle><div class=clsReportCriteriaHead align=center>";
					string head2 = "</div></td><td align=right><img height=20 alt='right curve' src='../images/right_curve.gif' width=10></td></tr></table>";
					string head3 = "<table cellspacing=0 cellpadding=1 width=100% bgcolor=#6699cc border=0><tr><td valign=center align=middle><div id='";
					string head4 = "'></div></td></tr></table><br>";
					elementTab = "<div class=\"tabPage\"><h2 class=\"tab\"><img id='imgElement' src='../images/buttonUncheck.gif' border=0>Element</h2><div id=\"treeDefinition\"></div><div id=\"treeDefinition\"></div></div>";
//					elementTree = GetElementTree();

					elementTree = GetElementTreeNew();

					elementHead = head1 + "1 Element" +  head2 + head3 + "tableElement" + head4;
					elementGroup = "var elementGroup = new criteriaGroup(\"tableElement\", 'elementGroup', 1,1);";
				}
			}
		}

		#region Web Form Designer generated code
		override protected void OnInit(EventArgs e) 
		{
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
		private void InitializeComponent() 
		{    
		}
		#endregion

		// CER 1439 comment out
		private string GetElementTree() 
		{
			string cacheName = CACHE_DEFINITIONTREE;
			//if (context.Cache[cacheName] == null) {

				string sql = @"
					SELECT EC.ElementCategoryId ElementId, ECR.ElementCategoryParent ElementParent, EC.Description, 1 HasChildren, 0 IsSelectable FROM TElementCategory EC
					INNER JOIN TElementCategoryRelation ECR ON EC.ElementCategoryId = ECR.ElementCategoryId
					WHERE ECR.ElementCategoryParent = '0'
				";	
				DataSet ds= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

				StringBuilder s = new StringBuilder();
				s.Append("e0 = new node(\"Element\", 1, 1);\n");

				DataTable dt = ds.Tables[0];
				DataRow dr= dt.Rows[0]; //CER 1439 from 1 to 0, change element order
				s.Append("e" + dr["ElementId"].ToString() + " = e0.appendNode(new node(\"" + dr["Description"] + "\",");
				s.Append("2,");
				s.Append("0,");
				s.Append("\"\",");
				s.Append("\"" + dr["ElementId"] + "\"));\n");

				//------------------------------
				DataRow dr1= dt.Rows[1]; 
				s.Append("e" + dr1["ElementId"].ToString() + " = e0.appendNode(new node(\"" + dr1["Description"] + "\",");
				s.Append("2,");
				s.Append("0,");
				s.Append("\"\",");
				s.Append("\"" + dr1["ElementId"] + "\"));\n");
				//------------------------------


                s.Append("var treeElement = null; var treeDefinition = new treeView(); treeDefinition.topNode = e0; treeDefinition.div = \"treeDefinition\"; treeDefinition.target = \"tableElement\"; treeDefinition.drawTree();");
				context.Cache[cacheName] = s.ToString();

		//	}
			//return (string)context.Cache[cacheName];
			return s.ToString();
		}

		//CER 1439 
		private string GetElementTreeNew() 
		{
			string cacheName = CACHE_ELEMENTTREE_PROGRAM;	//CACHE_DEFINITIONTREE;	//CACHE_ELEMENTTREE_PROGRAM;
			//if (context.Cache[cacheName] == null) {
				
			StringBuilder s = new StringBuilder();
			s.Append("e0 = new node(\"Element\", 1, 1);\n");
			
			string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
			DataSet ds = ui.GetElement(databaseName);
			DataTable dt = ds.Tables[0];
			foreach (DataRow dr in dt.Rows) 
			{
				s.Append("e" + dr["ElementId"].ToString() + " = e0.appendNode(new node(\"" + dr["Description"] + "\",");
				s.Append("2,");
				s.Append("0,");
				//s.Append("\"" + TREE_TARGET_ELEMENT + "\",");
				s.Append("\"\",");
				s.Append("\"" + dr["ElementId"] + "\"));\n");
			}
//			s.Append("var treeElement = new treeView(); treeElement.topNode = e0; treeElement.div = \"treeElement\"; treeElement.target = \"tableElement\"; treeElement.drawTree();");
            s.Append("var treeElement = null; var treeDefinition = new treeView(); treeDefinition.topNode = e0; treeDefinition.div = \"treeDefinition\"; treeDefinition.target = \"tableElement\"; treeDefinition.drawTree();");
			context.Cache[cacheName] = s.ToString();

			//}
			return (string)context.Cache[cacheName];
		}
	}
}
