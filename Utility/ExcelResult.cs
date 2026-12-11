using Advanced.Common;
using Microsoft.AspNetCore.Mvc;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace Advacnde.WebApp.Utility
{
    public class ExcelResult : IActionResult
    {
        private string _ExcelName;
        private List<ExcelDataResource> _ExcelDataResources;

        /// <summary>
        /// 如果没有时间就默认以当前时间为文件名称
        /// </summary>
        /// <param name="excelDataResources"></param>
        public ExcelResult(List<ExcelDataResource> excelDataResources) : this(DateTime.Now.ToString("yyyyMMddHHmmssffffff"), excelDataResources)
        {
        }

        /// <summary>
        /// 构造函数
        /// </summary>
        /// <param name="excelName">文件名称</param>
        /// <param name="excelDataResources">数据源</param>
        public ExcelResult(string excelName, List<ExcelDataResource> excelDataResources)
        {
            this._ExcelName = $"{excelName}.xlsx";
            this._ExcelDataResources = excelDataResources;
        }

        public Task ExecuteResultAsync(ActionContext context)
        {
            return Task.Run(() =>
            {
                MemoryStream memoryStream = ExcelOperationHelper.ExcelToMemoryStream(_ExcelDataResources, _ExcelName);
                context.HttpContext.Response.Body = memoryStream;
                context.HttpContext.Response.ContentType = "application/ms-excel"; 
            });
        }
    }
}
