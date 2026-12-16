/*
 * This file is part of the Buildings and Habitats object Model (BHoM)
 * Copyright (c) 2015 - 2027, the respective contributors. All rights reserved.
 *
 * Each contributor holds copyright over their respective contributions.
 * The project versioning (Git) records all such contribution source information.
 *
 *
 * The BHoM is free software: you can redistribute it and/or modify
 * it under the terms of the GNU Lesser General Public License as published by
 * the Free Software Foundation, either version 3.0 of the License, or
 * (at your option) any later version.
 *
 * The BHoM is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
 * GNU Lesser General Public License for more details.
 *
 * You should have received a copy of the GNU Lesser General Public License
 * along with this code. If not, see <https://www.gnu.org/licenses/lgpl-3.0.html>.
 */

using BH.Engine.Serialiser;
using BH.oM.UI;
using BH.UI.Base;
using BH.UI.Excel.Global;
using BH.UI.Excel.Templates;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml;

namespace BH.UI.Excel.Addin
{
    [ComVisible(true)]
    public partial class Ribbon : ExcelRibbon
    {
        /*******************************************/
        /**** Override Methods                  ****/
        /*******************************************/

        public override string GetCustomUI(string RibbonID)
        {
            IEnumerable<string> customTabNames = AddIn.CustomEntryShells.Values
                .Select(e => e.TabName)
                .Distinct();

            string customTabsXml = string.Concat(customTabNames.Select(tabName =>
                $"<tab id='custom_{Sanitise(tabName)}' label='{Escape(tabName)}'>{GetCustomRibbonXml(tabName)}</tab>"));

            string ribbonxml = $@"
      <customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui' loadImage='LoadImage'>
      <ribbon>
        <tabs>
          <tab id='bhomTab' label='BHoM'>
            {GetRibbonXml()}
            <group id='ui' label='UI'>
                <button id='expand' onAction='RunExpand' label='Expand list' imageMso='OutlineExpandAll' supertip='Take a list stored in a single cell and expand over multiple cells (one cell per item in the list).'/>
                <button id='condense' onAction='RunCondense' label='Condense cells' imageMso='CollapseAll' supertip='Take a group of cells and store their content as a list in a single cell.'/>
                <button id='internalise' onAction='Internalise' label='Internalise data' imageMso='RecordsSaveRecord' supertip='Save the value of the selected cells so that the values will be available when the file is reopened.' />
            </group>
            <group id='help' label='Help'>
                <button id='xlwiki' onAction='OpenLink' size='large' label='BHoM Excel Wiki' imageMso='Help' tag='{BH.Engine.Excel.Query.ExcelUIWiki()}' supertip='Go to the BHoM Excel plugin wiki to view help documentation relating to this plugin.' />
                <button id='mainwiki' onAction='OpenLink' label='BHoM Wiki' imageMso='Help' tag='{Engine.Base.Query.DocumentationURL()}' supertip='Go to the core BHoM wiki to view documentation relating the BHoM.' />
                <button id='bhomxyz' onAction='OpenLink' imageMso='GetExternalDataFromWeb' label='bhom.xyz' tag='{Engine.Base.Query.BHoMWebsiteURL()}' supertip='Visit the BHoM website.' />
            </group>
          </tab>
          {customTabsXml}
        </tabs>
      </ribbon>
    </customUI>";
            return ribbonxml;
        }

        /*******************************************/

        public override void OnBeginShutdown(ref Array custom)
        {
            AddIn addIn = AddIn.Instance;
            if (addIn != null)
                addIn.AutoClose();

            base.OnBeginShutdown(ref custom);
        }


        /*******************************************/
        /**** Methods                           ****/
        /*******************************************/

        public static string GetRibbonXml()
        {
            Dictionary<string, XmlElement> groups = new Dictionary<string, XmlElement>();
            Dictionary<string, Dictionary<int, XmlElement>> boxes = new Dictionary<string, Dictionary<int, XmlElement>>();
            XmlDocument doc = new XmlDocument();
            XmlElement root = doc.CreateElement("root");
            doc.AppendChild(root);
            foreach (CallerFormula caller in AddIn.CallerShells.Values)
            {
                try
                {
                    XmlElement group;
                    groups.TryGetValue(caller.Category, out group);
                    if (group == null)
                    {
                        group = (XmlElement)root.AppendChild(doc.CreateElement("group"));
                        group.SetAttribute("id", caller.Category);
                        group.SetAttribute("label", caller.Category);
                        groups.Add(caller.Category, group);
                        boxes.Add(caller.Category, new Dictionary<int, XmlElement>());
                    }
                    if (!boxes[caller.Category].ContainsKey(caller.Caller.GroupIndex))
                        boxes[caller.Category].Add(caller.Caller.GroupIndex, doc.CreateElement("box"));

                    XmlElement box = boxes[caller.Category][caller.Caller.GroupIndex];
                    box.SetAttribute("id", caller.Category + "-group" + caller.Caller.GroupIndex);
                    box.SetAttribute("boxStyle", "vertical");

                    XmlDocument tmp = new XmlDocument();
                    tmp.LoadXml(caller.GetRibbonXml());
                    box.AppendChild(doc.ImportNode(tmp.DocumentElement, true));
                }
                catch (Exception e)
                {
                    Console.WriteLine(e.Message);
                }
            }

            foreach (var kvp in boxes)
            {
                List<int> ordered = kvp.Value.Keys.ToList();
                ordered.Sort();
                foreach (int i in ordered)
                {
                    groups[kvp.Key].AppendChild(kvp.Value[i]);
                    var sep = doc.CreateElement("separator");
                    sep.SetAttribute("id", $"sep-{kvp.Key}-{i}");
                    groups[kvp.Key].AppendChild(sep);
                }
                groups[kvp.Key].RemoveChild(groups[kvp.Key].LastChild);
            }
            return root.InnerXml;
        }

        /*******************************************/

        public Bitmap GetImage(IRibbonControl control)
        {
            if (control.Id == "enableBtn")
                return BH.UI.Excel.Properties.Resources.BHoM_Logo;

            Templates.CallerFormula caller = GetCaller(control.Id);
            if (caller != null)
                return caller.Caller.Icon_24x24;

            if (AddIn.CustomEntryShells.TryGetValue(control.Id, out CustomRibbonEntry entry))
                return entry.Icon;

            return null;
        }

        /*******************************************/

        public string GetContent(IRibbonControl control)
        {
            Templates.CallerFormula caller = GetCaller(control.Id);
            if (caller != null)
                return caller.GetInnerRibbonXml();
            return null;
        }

        /*******************************************/

        public static CallerFormula GetCaller(string caller)
        {
            if (AddIn.CallerShells.ContainsKey(caller))
            {
                return AddIn.CallerShells[caller];
            }
            return null;
        }

        /*******************************************/

        public void FillFormula(IRibbonControl control)
        {
            Templates.CallerFormula caller = GetCaller(control.Tag);
            if (caller == null)
                return;
            caller.Select(control.Id);
        }

        /*******************************************/

        public void FillCustomFormula(IRibbonControl control)
        {
            if (!AddIn.CustomEntryShells.TryGetValue(control.Tag, out CustomRibbonEntry entry))
                return;

            try
            {
                object item = BH.Engine.Serialiser.Convert.FromJson(entry.ItemJson);
                CallerFormula formula = AddIn.InstantiateCaller(entry.CallerType.Name, item);
                if (formula == null)
                    return;

                ExcelAsyncUtil.QueueAsMacro(() => formula.FillFormula(AddIn.CurrentSelection()));
            }
            catch (Exception e)
            {
                BH.Engine.Base.Compute.RecordWarning(e, $"Failed to fill custom formula. Tab: {entry.TabName}, Category: {entry.Category}.");
            }
        }

        /*******************************************/

        public void OpenLink(IRibbonControl control)
        {
            System.Diagnostics.Process.Start(control.Tag);
        }

        /*******************************************/

        public static string GetCustomRibbonXml(string tabName)
        {
            Dictionary<string, XmlElement> groups = new Dictionary<string, XmlElement>();
            Dictionary<string, Dictionary<int, XmlElement>> boxes = new Dictionary<string, Dictionary<int, XmlElement>>();
            XmlDocument doc = new XmlDocument();
            XmlElement root = doc.CreateElement("root");
            doc.AppendChild(root);

            foreach (KeyValuePair<string, CustomRibbonEntry> kvp in AddIn.CustomEntryShells.Where(kvp => kvp.Value.TabName == tabName))
            {
                string id = kvp.Key;
                CustomRibbonEntry entry = kvp.Value;

                // Resolve display name and description via a temporary Caller instance.
                string label = entry.Category;
                string supertip = "";
                try
                {
                    Caller temp = Activator.CreateInstance(entry.CallerType) as Caller;
                    if (temp != null)
                    {
                        object item = BH.Engine.Serialiser.Convert.FromJson(entry.ItemJson);
                        temp.SetItem(item);
                        label = temp.Name;
                        supertip = temp.Description;
                    }
                }
                catch { }

                // Get or create the group for this entry's category.
                XmlElement group;
                if (!groups.TryGetValue(entry.Category, out group))
                {
                    group = (XmlElement)root.AppendChild(doc.CreateElement("group"));
                    group.SetAttribute("id", Sanitise(tabName) + "_" + Sanitise(entry.Category));
                    group.SetAttribute("label", entry.Category);
                    groups[entry.Category] = group;
                    boxes[entry.Category] = new Dictionary<int, XmlElement>();
                }

                // Get or create the vertical box for this GroupIndex.
                if (!boxes[entry.Category].ContainsKey(entry.GroupIndex))
                    boxes[entry.Category][entry.GroupIndex] = doc.CreateElement("box");

                XmlElement box = boxes[entry.Category][entry.GroupIndex];
                box.SetAttribute("id", Sanitise(tabName) + "_" + Sanitise(entry.Category) + "_group" + entry.GroupIndex);
                box.SetAttribute("boxStyle", "vertical");

                XmlElement btn = doc.CreateElement("button");
                btn.SetAttribute("id", id);
                btn.SetAttribute("tag", id);
                btn.SetAttribute("onAction", "FillCustomFormula");
                btn.SetAttribute("getImage", "GetImage");
                btn.SetAttribute("label", label);
                btn.SetAttribute("screentip", label);
                if (!string.IsNullOrEmpty(supertip))
                    btn.SetAttribute("supertip", supertip);
                box.AppendChild(btn);
            }

            // Append boxes to their groups in GroupIndex order, separated by separators.
            foreach (KeyValuePair<string, Dictionary<int, XmlElement>> kvp in boxes)
            {
                List<int> ordered = kvp.Value.Keys.ToList();
                ordered.Sort();
                foreach (int i in ordered)
                {
                    groups[kvp.Key].AppendChild(kvp.Value[i]);
                    XmlElement sep = doc.CreateElement("separator");
                    sep.SetAttribute("id", $"sep-custom-{Sanitise(tabName)}-{Sanitise(kvp.Key)}-{i}");
                    groups[kvp.Key].AppendChild(sep);
                }
                groups[kvp.Key].RemoveChild(groups[kvp.Key].LastChild);
            }

            return root.InnerXml;
        }


        /*******************************************/
        /**** Private Methods                   ****/
        /*******************************************/

        private static string Sanitise(string s)
        {
            return new string(s.Select(c => char.IsLetterOrDigit(c) ? c : '_').ToArray());
        }

        /*******************************************/

        private static string Escape(string s)
        {
            return System.Security.SecurityElement.Escape(s);
        }

        /*******************************************/
    }
}







