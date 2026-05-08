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
    public class NdbOfficeWriterNDBEARSIt3 : NdbOfficeWriterNDBEARSItt
    {

        public NdbOfficeWriterNDBEARSIt3(){

            ReportId = "NDBEARSIt3";
            ReportName = "EARS Item 3";
            TemplateFileName = "EARSItem3.xlsx";

            elementIdList = @"75630,75629,75632,75631,75209,75210,75211,75212,75213,75214,75215,75216,75217,75218,75219,75220";



        }

        protected override void GetTimeList()
        {
            this.TimeList = this.TimeIn.Split(new Char[] { ',' })[0] + "09";
        }
              
        
    }
}