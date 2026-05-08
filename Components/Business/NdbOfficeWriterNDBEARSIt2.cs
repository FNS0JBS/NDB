using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBEARSIt2 : NdbOfficeWriterNDBEARSItt
    {

        public NdbOfficeWriterNDBEARSIt2(){

            ReportId = "NDBEARSIt2";
            ReportName = "EARS Item 2";
            TemplateFileName = "EARSItem2.xlsx";

            elementIdList = @"75201,75202,75522,75521,75013,75203,75204,75524,75523,75014,75205,75206,75526,75525,75015,75207,75208,75528,75527,75016,75037,75038,75530,75529,75017";
            
        }

        protected override void GetTimeList()
        {
            this.TimeList = this.TimeIn.Split(new Char[] { ',' })[0] + "09";
        }
              
        
    }
}