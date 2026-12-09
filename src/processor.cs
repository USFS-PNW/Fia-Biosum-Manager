using System;

namespace FIA_Biosum_Manager
{
    /// <summary>
    /// Objects and logic for processing cutlist into BioSum output
    /// </summary>
    public class processor
    {
        private string m_strScenarioId = "";
        private string m_strOpcostTableName = "OpCost_Input";
        private string m_strTvvTableName = "TreeVolValLowSlope";
        private string m_strDebugFile ="";
        private System.Collections.Generic.List<tree> m_trees;
        private scenarioHarvestMethod m_scenarioHarvestMethod;
        private scenarioMoveInCost m_scenarioMoveInCost;
        private System.Collections.Generic.IDictionary<string, prescription> m_prescriptions;
        private System.Collections.Generic.IList<harvestMethod> m_harvestMethodList;
        private Escalators m_escalators;
        private ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem_Collection m_speciesDiamValueCollection; 
        public System.Collections.Generic.List<string> m_standsWithNoYardingDistance;
        private string m_strSqliteConnection;

        private SQLite.ADO.DataMgr _SQLite = new SQLite.ADO.DataMgr();
        public SQLite.ADO.DataMgr SQLite
        {
            get { return _SQLite; }
            set { _SQLite = value; }
        }
        public const int MIN_YARD_DIST_FT = 0;

        public processor(string strDebugFile, string strScenarioId, string sqliteTempDb)
        {
            m_strDebugFile = strDebugFile;
            m_strScenarioId = strScenarioId;
            m_strSqliteConnection = sqliteTempDb;
            SQLite.OpenConnection(SQLite.GetConnectionString(m_strSqliteConnection));
            // Attach to rule definitions database; Seems to be connection-specific
            string strScenarioDB =
                frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim() +
                "\\processor\\" + Tables.ProcessorScenarioRuleDefinitions.DefaultDbFile;
            string strSql = "ATTACH DATABASE '" + strScenarioDB + "' AS definitions";
            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                frmMain.g_oUtils.WriteText(m_strDebugFile, "Execute SQL: " + strSql + "\r\n");
            SQLite.SqlNonQuery(SQLite.m_Connection, strSql);
        }
        
        public int LoadTrees(string p_strVariant, string p_strRxPackage, string p_strCondTableName, string p_strPlotTableName,
                             string p_strRefHarvestDatabase, string p_strRefHarvestMethodTableName, string p_strRxDatabase, 
                             string p_strRxTableName, string p_strMasterDatabase)
        {
            //Load harvest methods; Prescription load depends on harvest methods
            m_harvestMethodList = LoadHarvestMethods(p_strRefHarvestDatabase, p_strRefHarvestMethodTableName);
            //If harvest methods didn't load, stop processing
            if (m_harvestMethodList == null)
            {
                return -1;
            }

            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.loadTrees BEGIN \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Variant: " + p_strVariant + " Package: " + p_strRxPackage + "\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }

            //Load prescriptions into reference dictionary
            m_prescriptions = LoadPrescriptions(p_strRxDatabase, p_strRxTableName);
            //Load diameter variables into reference object
            m_scenarioHarvestMethod = LoadScenarioHarvestMethod(m_strScenarioId);
            //Load escalators into reference object
            m_escalators = LoadEscalators();
            //Load move-in costs into reference object
            m_scenarioMoveInCost = LoadScenarioMoveInCost(m_strScenarioId);
            m_standsWithNoYardingDistance = new System.Collections.Generic.List<string>();

            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                frmMain.g_oUtils.WriteText(m_strDebugFile, "loadTrees: Diameter Variables in Use: " + m_scenarioHarvestMethod.ToString() + "\r\n");

            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(m_strSqliteConnection)))
            {
                conn.Open();
                // Attach fvs_CutTreeTvbc table
                string strSQL = $@"ATTACH '{frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim()}\{Tables.FVS.DefaultFVSTreeListDbFile}' AS CUTLIST";
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "START: " + System.DateTime.Now.ToString() + "\r\n" + strSQL + "\r\n");
                SQLite.SqlQueryReader(conn, strSQL);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "DONE:" + System.DateTime.Now.ToString() + "\r\n\r\n");
                // Attach master.db
                strSQL = $@"ATTACH '{p_strMasterDatabase}' AS MASTER";
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "START: " + System.DateTime.Now.ToString() + "\r\n" + strSQL + "\r\n");
                SQLite.SqlQueryReader(conn, strSQL);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "DONE:" + System.DateTime.Now.ToString() + "\r\n\r\n");
                strSQL = "SELECT z.biosum_cond_id, c.biosum_plot_id, z.rxCycle, z.rx, z.rxYear, z.dbh, z.tpa, " +
                                "z.volCfNet, z.volcfnet_bark, z.volTsGrs, z.voltsgrs_bark, z.drybio_ag, z.drybio_bole, z.drybio_bole_bark, z.drybio_branch, " +
                                "z.drybio_stem, z.drybio_stem_bark, z.drybio_stump, z.drybio_stump_bark, z.wood_sg_adj, z.bark_sg_adj, " +
                                "z.FvsCreatedTree_YN, z.WOODLAND_YN, z.fvs_tree_id, " +
                                "z.fvs_species, z.volCfGrs, c.slope, c.elev, c.gis_yard_dist_ft " +
                                "FROM " + Tables.FVS.DefaultFVSCutTreeTvbcTableName + " z, " +
                                "(SELECT p.biosum_plot_id,p.gis_yard_dist_ft,p.elev,d.biosum_cond_id,d.slope FROM " +
                                p_strPlotTableName + " p INNER JOIN " + p_strCondTableName + " d ON p.biosum_plot_id = d.biosum_plot_id) c " +
                                "WHERE z.rxpackage='" + p_strRxPackage + "' AND z.fvs_variant = '" + p_strVariant + "' AND " +
                                "z.biosum_cond_id = c.biosum_cond_id";
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "START: " + System.DateTime.Now.ToString() + "\r\n" + strSQL + "\r\n");
                SQLite.SqlQueryReader(conn, strSQL);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "DONE:" + System.DateTime.Now.ToString() + "\r\n\r\n");
                
                if (SQLite.m_DataReader.HasRows)
                {
                    m_trees = new System.Collections.Generic.List<tree>();
                    while (SQLite.m_DataReader.Read())
                    {
                        tree newTree = new tree();
                        try
                        {
                            newTree.DebugFile = m_strDebugFile;
                            newTree.CondId = Convert.ToString(SQLite.m_DataReader["biosum_cond_id"]).Trim();
                            newTree.PlotId = Convert.ToString(SQLite.m_DataReader["biosum_plot_id"]).Trim();
                            newTree.FvsTreeId = Convert.ToString(SQLite.m_DataReader["fvs_tree_id"]).Trim();
                            newTree.RxCycle = Convert.ToString(SQLite.m_DataReader["rxCycle"]).Trim();
                            newTree.RxPackage = p_strRxPackage;
                            newTree.Rx = Convert.ToString(SQLite.m_DataReader["rx"]).Trim();
                            newTree.RxYear = Convert.ToString(SQLite.m_DataReader["rxYear"]).Trim();
                            newTree.Dbh = Convert.ToDouble(SQLite.m_DataReader["dbh"]);
                            newTree.Tpa = Convert.ToDouble(SQLite.m_DataReader["tpa"]);
                            // oven dry weights
                            const double WATER_WEIGHT = 62.4;
                            double woodSgAdj = Convert.ToDouble(SQLite.m_DataReader["wood_sg_adj"]);
                            double barkSgAdj = Convert.ToDouble(SQLite.m_DataReader["bark_sg_adj"]);
                            newTree.OdWgtWood = woodSgAdj * WATER_WEIGHT;
                            newTree.OdWgtBark = barkSgAdj * WATER_WEIGHT;
                            newTree.OdWgtBranch = (0.65 * newTree.OdWgtWood) + (0.35 * newTree.OdWgtBark);
                            string strIsWoodlandSpecies = Convert.ToString(SQLite.m_DataReader["WOODLAND_YN"]).Trim();
                            if (strIsWoodlandSpecies == "Y")
                            {
                                newTree.IsWoodlandSpecies = true;
                            }

                            // Special processing for saplings, woodland species where volCfNet may be null
                            if (SQLite.m_DataReader["volCfNet"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.VolCfNet = 0;
                            }
                            else
                            {
                                newTree.VolCfNet = Convert.ToDouble(SQLite.m_DataReader["volCfNet"]);
                            }
                            if (SQLite.m_DataReader["volCfNet_Bark"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.VolCfNetBark = 0;
                            }
                            else
                            {
                                newTree.VolCfNetBark = Convert.ToDouble(SQLite.m_DataReader["volCfNet_Bark"]);
                            }
                            // Special processing for saplings, woodland species where volCfGrs may be null
                            if (SQLite.m_DataReader["volCfGrs"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.VolCfGrs = 0;
                            }
                            else
                            {
                                newTree.VolCfGrs = Convert.ToDouble(SQLite.m_DataReader["volCfGrs"]);
                            }
                            if (SQLite.m_DataReader["volTsGrs"] == System.DBNull.Value && !newTree.IsWoodlandSpecies)
                            {
                                newTree.VolTsGrs = 0;
                            }
                            else
                            {
                                newTree.VolTsGrs = Convert.ToDouble(SQLite.m_DataReader["volTsGrs"]);
                            }
                            if (SQLite.m_DataReader["voltsgrs_bark"] == System.DBNull.Value && !newTree.IsWoodlandSpecies)
                            {
                                newTree.VolTsGrsBark = 0;
                            }
                            else
                            {
                                newTree.VolTsGrsBark = Convert.ToDouble(SQLite.m_DataReader["voltsgrs_bark"]);
                            }
                            newTree.DryBioAg = Convert.ToDouble(SQLite.m_DataReader["drybio_ag"]);
                            // Special processing for saplings, woodland species where drybio_bole may be null
                            if (SQLite.m_DataReader["drybio_bole"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.DryBioBole = 0;
                            }
                            else
                            {
                                newTree.DryBioBole= Convert.ToDouble(SQLite.m_DataReader["drybio_bole"]);
                            }
                            if (SQLite.m_DataReader["drybio_bole_bark"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.DryBioBoleBark = 0;
                            }
                            else
                            {
                                newTree.DryBioBoleBark = Convert.ToDouble(SQLite.m_DataReader["drybio_bole_bark"]);
                            }
                            if (SQLite.m_DataReader["drybio_branch"] == System.DBNull.Value && (newTree.IsWoodlandSpecies))
                            {
                                newTree.DryBioBranch = 0;
                            }
                            else
                            {
                                newTree.DryBioBranch = Convert.ToDouble(SQLite.m_DataReader["drybio_branch"]);
                            }
                            if (SQLite.m_DataReader["drybio_stem"] == System.DBNull.Value && (newTree.IsWoodlandSpecies))
                            {
                                newTree.DryBioStem = 0;
                            }
                            else
                            {
                                newTree.DryBioStem = Convert.ToDouble(SQLite.m_DataReader["drybio_stem"]);
                            }
                            if (SQLite.m_DataReader["drybio_stem_bark"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.DryBioStemBark = 0;
                            }
                            else
                            {
                                newTree.DryBioStemBark = Convert.ToDouble(SQLite.m_DataReader["drybio_stem_bark"]);
                            }
                            if (SQLite.m_DataReader["drybio_stump"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.DryBioStump = 0;
                            }
                            else
                            {
                                newTree.DryBioStump = Convert.ToDouble(SQLite.m_DataReader["drybio_stump"]);
                            }
                            if (SQLite.m_DataReader["drybio_stump_bark"] == System.DBNull.Value && (newTree.IsSapling || newTree.IsWoodlandSpecies))
                            {
                                newTree.DryBioStumpBark = 0;
                            }
                            else
                            {
                                newTree.DryBioStumpBark = Convert.ToDouble(SQLite.m_DataReader["drybio_stump_bark"]);
                            }
                        }
                        catch (Exception e)
                        {
                            frmMain.g_oUtils.WriteText(m_strDebugFile, "loadTrees: Unable to load fvs_tree_id: " + newTree.FvsTreeId + " due to null values!\r\n");
                            frmMain.g_oUtils.WriteText(m_strDebugFile, "loadTrees: Process aborted for variant: " + p_strVariant + " rxPackage: " + p_strRxPackage + "!\r\n");
                            SQLite.m_DataReader.Close();
                            string strErrorMessage = "Unable to process selected variant/package due to missing tree weights or volume! " +
                                                     "Please run 'Step 4 - Post-processing audit check' from the 'FVS Output Data' menu" +
                                                     " to identify the trees.";
                            System.Windows.Forms.MessageBox.Show(strErrorMessage, "FIA Biosum");
                            return -1;
                        }

                        newTree.Slope = Convert.ToInt32(SQLite.m_DataReader["slope"]);
                        // find default harvest methods in prescription in case we need them
                        harvestMethod objDefaultHarvestMethodLowSlope = null;
                        harvestMethod objDefaultHarvestMethodSteepSlope = null;
                        prescription currentPrescription = null;
                        m_prescriptions.TryGetValue(newTree.Rx, out currentPrescription);
                        if (currentPrescription != null)
                        {
                            objDefaultHarvestMethodLowSlope = currentPrescription.HarvestMethodLowSlope;
                            objDefaultHarvestMethodSteepSlope = currentPrescription.HarvestMethodSteepSlope;
                        }

                        if (newTree.Slope < m_scenarioHarvestMethod.SteepSlopePct)
                        {
                            // assign low slope harvest method if not rx
                            if ((m_scenarioHarvestMethod.HarvMethodSelection.Equals(HarvestMethodSelection.SELECTED)) &&
                                 m_scenarioHarvestMethod.HarvestMethodLowSlope != null)
                            {
                                newTree.HarvestMethod = m_scenarioHarvestMethod.HarvestMethodLowSlope;
                            }
                            else
                            {
                                newTree.HarvestMethod = objDefaultHarvestMethodLowSlope;
                            }
                        }
                        else
                        {
                            // assign steep slope harvest method if not rx
                            if ((m_scenarioHarvestMethod.HarvMethodSelection.Equals(HarvestMethodSelection.SELECTED)) &&
                                 m_scenarioHarvestMethod.HarvestMethodSteepSlope != null)
                            {
                                newTree.HarvestMethod = m_scenarioHarvestMethod.HarvestMethodSteepSlope;
                            }
                            else
                            {
                                newTree.HarvestMethod = objDefaultHarvestMethodSteepSlope;
                            }
                        }
                        if (Convert.ToString(SQLite.m_DataReader["FvsCreatedTree_YN"]).Trim().ToUpper() == "Y")
                        {
                            newTree.FvsCreatedTree = true;
                            // only use fvs_species from cut list if it is an FVS created tree
                            // convert to int to get rid of leading 0
                            int intSpcd = Convert.ToInt16(SQLite.m_DataReader["fvs_species"]);
                            newTree.SpCd = Convert.ToString(intSpcd);
                        }
                        newTree.Elevation = Convert.ToInt32(SQLite.m_DataReader["elev"]);
                        if (SQLite.m_DataReader["gis_yard_dist_ft"] == System.DBNull.Value)
                            newTree.YardingDistance = -1;
                        else
                            newTree.YardingDistance = Convert.ToDouble(SQLite.m_DataReader["gis_yard_dist_ft"]);

                        // only process the tree if it has a valid yarding distance
                        if (newTree.YardingDistance >= MIN_YARD_DIST_FT)
                        { 
                            m_trees.Add(newTree); 
                        }
                        else
                        {
                            // otherwise add it to the list of dropped stands
                            if (!m_standsWithNoYardingDistance.Contains(newTree.CondId))
                                m_standsWithNoYardingDistance.Add(newTree.CondId);
                        }
                        
                    }
                }
            }

            if (m_standsWithNoYardingDistance.Count > 0)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "// !! " + Convert.ToString(m_standsWithNoYardingDistance.Count) + " stands had no valid yarding distance and were excluded from processing \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "// The stand ids are listed below !!  \r\n");
                foreach (var item in m_standsWithNoYardingDistance)
                {
                    frmMain.g_oUtils.WriteText(m_strDebugFile, $@"// {item}" + " \r\n");
                }
            }
            
            if (frmMain.g_bDebug)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.loadTrees END \r\n");
                if (m_trees != null)
                {
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//Loaded " + m_trees.Count + " trees \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
                }
                else
                {
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//No trees were loaded from the cut list. \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//This query didn't return any rows: \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//SELECT z.biosum_cond_id, c.biosum_plot_id, z.rxCycle, z.rx, z.rxYear, z.dbh, z.tpa, z.volCfNet, z.drybiot, \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//z.drybiom,z.FvsCreatedTree_YN, z.fvs_tree_id, z.fvs_species, z.volCfGrs, c.slope, c.elev, \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//c.gis_yard_dist_ft FROM fvs_CutTreeTvbc z,  \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//(SELECT p.biosum_plot_id,p.gis_yard_dist_ft,p.elev,d.biosum_cond_id,d.slope FROM plot p INNER JOIN cond d ON p.biosum_plot_id = d.biosum_plot_id) c \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, $@"//WHERE z.rxpackage='{p_strRxPackage}' AND z.fvs_variant = '{p_strVariant}' AND z.biosum_cond_id = c.biosum_cond_id  \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
                    return -1;
                }                
            }
            return 0;
        }

        public int UpdateTrees(string p_strVariant, string p_strRxPackage, string p_strTreeDbPath, string p_strTreeTableName, 
            string p_strTreeSpeciesDbPath, string p_strTreeSpeciesTableName, string p_strTravelTimesDbPath, string p_strTravelTimesTable, 
            ProcessorScenarioItem oProcessorScenarioItem, bool blnCreateReconcilationTable)
        {
            if (m_trees == null)
            {
                System.Text.StringBuilder sb = new System.Text.StringBuilder();
                sb.Append("No cut trees have been loaded for this scenario, variant, package combination. ");
                sb.Append("Auxillary tree data cannot be appended!\r\n");
                sb.Append($@"Review the log at {m_strDebugFile}.");
                System.Windows.MessageBox.Show(sb.ToString(),
                    "FIA Biosum", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error);
                return -1;
            }

            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.updateTrees BEGIN \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }

            //Attach tree species database
            SQLite.SqlNonQuery(SQLite.m_Connection, $@"ATTACH '{p_strTreeSpeciesDbPath}' AS SPECIES_REF");
            //Load species groups into reference dictionary
            System.Collections.Generic.IDictionary<string, treeSpecies> dictTreeSpecies = LoadTreeSpecies(p_strTreeSpeciesTableName);
            SQLite.SqlNonQuery(SQLite.m_Connection, $@"DETACH SPECIES_REF");
            //Load species diam values into reference dictionary
            m_speciesDiamValueCollection = oProcessorScenarioItem.m_oTreeSpeciesAndDbhDollarValuesItem_Collection;
            System.Collections.Generic.IDictionary<string, ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem> dictSpeciesDiamValues 
                = LoadSpeciesDiamValues();
            //Load diameter groups into reference list
            System.Collections.Generic.List<treeDiamGroup> listDiamGroups = LoadTreeDiamGroups();
            System.Collections.Generic.IDictionary<string, double> dictTravelTimes = null;
            if (m_scenarioMoveInCost.MoveInTimeMultiplier > 0)
            {
                //Load travel times
                if (!string.IsNullOrEmpty(p_strTravelTimesTable))
                {
                    dictTravelTimes = LoadTravelTimes(p_strTravelTimesDbPath, p_strTravelTimesTable);
                }
                
                //Abort if travel times have not been loaded
                if (dictTravelTimes == null || dictTravelTimes.Count == 0)
                {
                    System.Windows.MessageBox.Show("Move-in Time Multiplier is set to 0 but there are no valid entries in the travel_time table. " +
                        "This is not a valid configuration. Process halted!",
                        "FIA Biosum", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error);
                    return -1;
                }
            }

            if (dictTreeSpecies == null)
            {
                System.Windows.MessageBox.Show("Some reference data is unavailable. Processor cannot continue. Process halted!",
                    "FIA Biosum", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error);
                return -1;
            }

            //Query TREE table to get original FIA species codes
            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(p_strTreeDbPath)))
            {
                conn.Open();
                string strFvsCutTreeDb = $@"{ frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim() }\{ Tables.FVS.DefaultFVSTreeListDbFile}";
                string strSQL = $@"ATTACH '{strFvsCutTreeDb}' AS CUT_TREE";
                SQLite.SqlNonQuery(conn, strSQL);
                strSQL = "SELECT DISTINCT t.fvs_tree_id, t.biosum_cond_id, t.spcd " +
                    "FROM " + p_strTreeTableName + " t, " + Tables.FVS.DefaultFVSCutTreeTvbcTableName + " z " +
                    "WHERE trim(t.fvs_tree_id) = z.fvs_tree_id " +
                    "AND t.biosum_cond_id = z.biosum_cond_id " +
                    "AND z.rxpackage='" + p_strRxPackage + "' " +
                    "GROUP BY t.fvs_tree_id, t.biosum_cond_id, t.spcd";

            SQLite.SqlQueryReader(conn, strSQL);
            if (SQLite.m_DataReader.HasRows)
            {
                System.Collections.Generic.Dictionary<String, String> dictSpCd = 
                    new System.Collections.Generic.Dictionary<string, string>();
                while (SQLite.m_DataReader.Read())
                {
                    string strTreeId = Convert.ToString(SQLite.m_DataReader["fvs_tree_id"]).Trim();
                    string strCondId = Convert.ToString(SQLite.m_DataReader["biosum_cond_id"]).Trim();
                    string strSpCd = Convert.ToString(SQLite.m_DataReader["spcd"]).Trim();
                    dictSpCd.Add(strCondId + "_" + strTreeId, strSpCd);
                }

                // Second pass at processing tree properties based on information from the cut list
                System.Collections.Generic.IList<tree> lstRemovetrees = new System.Collections.Generic.List<tree>();
                foreach (tree nextTree in m_trees)
                {
                    string strKey = nextTree.CondId + "_" + nextTree.FvsTreeId;
                    if (!nextTree.FvsCreatedTree)
                    {
                        nextTree.SpCd = dictSpCd[strKey];
                    }
                    // set tree species fields from treeSpecies dictionary
                    if (!dictTreeSpecies.ContainsKey(nextTree.SpCd))
                    {
                        System.Windows.Forms.MessageBox.Show("The fia_tree_species_ref table is missing either an entry or species group for variant " +
                        p_strVariant + " spcd " + nextTree.SpCd + ". Please resolve this issue before running Processor.",
                        "FIA Biosum", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                        return -1;
                    }

                    // set tree species fields from treeSpecies dictionary
                    treeSpecies foundSpecies = dictTreeSpecies[nextTree.SpCd];
                    nextTree.SpeciesGroup = foundSpecies.SpeciesGroup;
                    nextTree.DryToGreen = foundSpecies.DryToGreen;

                    // set diameter group from diameter group list
                    foreach (treeDiamGroup nextGroup in listDiamGroups)
                    {
                        if (nextTree.Dbh >= nextGroup.MinDiam &&
                            nextTree.Dbh <= nextGroup.MaxDiam)
                        {
                            nextTree.DiamGroup = nextGroup.DiamGroup;
                            break;
                        }
                    }

                    // set tree properties based on scenario_tree_species_diam_dollar_values
                    string strSpeciesDiamKey = nextTree.DiamGroup + "|" + nextTree.SpeciesGroup;
                    ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem dbhDollarValuesItem = null;
                    if (dictSpeciesDiamValues.TryGetValue(strSpeciesDiamKey, out dbhDollarValuesItem))
                    {
                            nextTree.DbhDollarValuesItem = dbhDollarValuesItem;
                    }
                    else
                    {
                        if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                            frmMain.g_oUtils.WriteText(m_strDebugFile, "loadTrees: Missing species diam values for diamGroup|speciesGroup " +
                                strSpeciesDiamKey + " - " + System.DateTime.Now.ToString() + "\r\n");
                    }
                    // saplings are never cull
                    if (nextTree.IsSapling == true)
                    {
                        nextTree.IsCull = false;
                    }
                        // woodland species are never cull
                        else if (nextTree.IsWoodlandSpecies == true)
                    {
                        nextTree.IsCull = false;
                    }
                    // set cull pct based on scenarioHarvestMethod.cullPctThreshold
                    else if (nextTree.VolCfNet < ((100 - m_scenarioHarvestMethod.CullPctThreshold) * nextTree.VolCfGrs / 100))
                    {
                        nextTree.IsCull = true;
                    }
                    else
                    {
                        nextTree.IsCull = false;
                    }
                    
                    //Populate travel_time from database
                    if (dictTravelTimes != null)
                    {
                        double dblTravelTime = 0;
                        if (dictTravelTimes.TryGetValue(nextTree.PlotId, out dblTravelTime))
                        {
                            nextTree.TravelTime = dblTravelTime;
                        }
                    }

                    // Apply move-in hours modifiers
                    if (m_scenarioMoveInCost.MoveInTimeMultiplier >= 0)
                        nextTree.TravelTime = nextTree.TravelTime * m_scenarioMoveInCost.MoveInTimeMultiplier;
                    if (m_scenarioMoveInCost.MoveInHoursAddend > 0)
                        nextTree.TravelTime = nextTree.TravelTime + m_scenarioMoveInCost.MoveInHoursAddend;

                    // Remove trees with no travel time if multiplier > 0
                    if (m_scenarioMoveInCost.MoveInTimeMultiplier > 0 && nextTree.TravelTime == 0)
                        lstRemovetrees.Add(nextTree);
                    
                    //Assign OpCostTreeType
                    nextTree.TreeType = ChooseOpCostTreeType(nextTree);
                    CalculateVolumeAndWeight(dictTreeSpecies, nextTree);
                }
                foreach (tree objTree in lstRemovetrees)
                {
                    m_trees.Remove(objTree);
                }
                    SQLite.m_DataReader.Close();
              }
            }
            
            // Create the reconcilation table, if desired
            if (blnCreateReconcilationTable == true)
            {
                CreateTreeReconcilationTable(p_strVariant, p_strRxPackage, p_strTreeDbPath, p_strTreeTableName);
            }

            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.updateTrees END \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }

            return 0;
        }

        private void CreateTreeReconcilationTable(string p_strVariant, string p_strRxPackage, string p_strMasterDatabase,
            string p_strTreeTableName)
        {
            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.CreateTreeReconcilationTable BEGIN \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }
            string strSQL = "SELECT fvs_tree_id, biosum_cond_id, tree, cn from " + p_strTreeTableName + " where fvs_tree_id is not null and biosum_cond_id is not null";
            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(m_strSqliteConnection)))
            {
                conn.Open();
                SQLite.SqlNonQuery(conn, $@"ATTACH '{p_strMasterDatabase}' AS MASTER");
                SQLite.SqlQueryReader(conn, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    short idxTree = 0;
                    short idxCn = 1;
                    System.Collections.Generic.IDictionary<string, System.Collections.Generic.List<string>> dictTreeTable =
                        new System.Collections.Generic.Dictionary<string, System.Collections.Generic.List<string>>();
                    while (SQLite.m_DataReader.Read())
                    {
                        System.Collections.Generic.List<string> treeList =
                            new System.Collections.Generic.List<string>();
                        string strFvsTreeId = Convert.ToString(SQLite.m_DataReader["fvs_tree_id"]).Trim();
                        string strKey = Convert.ToString(SQLite.m_DataReader["biosum_cond_id"]).Trim() + "_" + strFvsTreeId;
                        //This is stored as a number but we convert to string so we can store in list
                        string strTree = Convert.ToString(SQLite.m_DataReader["tree"]);
                        string strCn = Convert.ToString(SQLite.m_DataReader["cn"]).Trim();
                        treeList.Add(strTree);
                        treeList.Add(strCn);
                        dictTreeTable.Add(strKey, treeList);
                    }
                    SQLite.m_DataReader.Close();

                    string strTableName = p_strVariant + "_" + p_strRxPackage + "_reconcile_trees";

                    // drop reconcilation table if it already exists
                    if (SQLite.TableExist(conn, strTableName) == true)
                        SQLite.SqlNonQuery(conn, "DROP TABLE " + strTableName);

                    frmMain.g_oTables.m_oProcessor.CreateTreeReconcilationTable(SQLite, conn, strTableName);

                    string strTempCn = "9999";
                    string strTempTree = "9999";
                    System.Data.SQLite.SQLiteCommand command = conn.CreateCommand();
                    System.Data.SQLite.SQLiteTransaction transaction = conn.BeginTransaction(System.Data.IsolationLevel.ReadCommitted);  // Start a local transaction                    
                    command.Transaction = transaction;  // Assign transaction object for a pending local transaction
                    try
                    {
                        foreach (tree nextTree in m_trees)
                        {
                            string strKey = nextTree.CondId + "_" + nextTree.FvsTreeId;
                            if (dictTreeTable.ContainsKey(strKey))
                            {
                                System.Collections.Generic.List<string> treeList = dictTreeTable[strKey];
                                strTempTree = treeList[idxTree];
                                strTempCn = treeList[idxCn];
                            }
                            double merchValue = Convert.ToDouble(nextTree.DbhDollarValuesItem.MerchDollarPerCubicFootValue);
                            int merchPct = Convert.ToInt16(nextTree.DbhDollarValuesItem.MerchPercent);
                            double chipValue = Convert.ToDouble(nextTree.DbhDollarValuesItem.ChipsDollarPerCubicFootValue);
                            int chipPct = Convert.ToInt16(nextTree.DbhDollarValuesItem.ChipPercent);
                            double wood4Value = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood4DollarPerCubicFootValue);
                            int wood4Pct = Convert.ToInt16(nextTree.DbhDollarValuesItem.Wood4Percent);
                            double wood5Value = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood5DollarPerCubicFootValue);
                            int wood5Pct = Convert.ToInt16(nextTree.DbhDollarValuesItem.Wood5Percent);
                            double wood6Value = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood6DollarPerCubicFootValue);
                            int wood6Pct = Convert.ToInt16(nextTree.DbhDollarValuesItem.Wood6Percent);

                            SQLite.m_strSQL = "INSERT INTO " + strTableName + " " +
                            "(rxcycle, cn, fvs_tree_id, biosum_cond_id, biosum_plot_id, spcd, merchWtGt, nonMerchWtGt, drybio_bole, " +
                            "drybio_bole_bark, drybio_branch, drybio_stem, drybio_stem_bark, drybio_stump, drybio_stump_bark, " +
                            "drybio_ag, volCfNet, volcfnet_bark, volCfGrs, volTsGrs, voltsgrs_bark, odWgtWood, odWgtBark, " +
                            "odWgtBranch, dryToGreen, tpa, dbh, species_group, isSapling, isWoodland," +
                            "isCull, diam_group, merch_value, merch_pct, chip_value, chip_pct, wood4_value, wood4_pct, " +
                            "wood5_value, wood5_pct,  wood6_value, wood6_pct, opcost_type, biosum_category)" +
                            "VALUES ('" + nextTree.RxCycle + "','" + strTempCn + "', '" + strTempTree + "', '" + nextTree.CondId + "', '" + nextTree.PlotId + "', " +
                            nextTree.SpCd + ", " + nextTree.MerchWtGtPa + ", " + nextTree.NonMerchWtGtPa + ", " + nextTree.DryBioBole + ", " +
                            nextTree.DryBioBoleBark + ", " + nextTree.DryBioBranch + ", " + nextTree.DryBioStem + ", " + nextTree.DryBioStemBark + ", " +
                            nextTree.DryBioStump + ", " + nextTree.DryBioStumpBark + ", " + 
                            nextTree.DryBioAg + ", " + nextTree.VolCfNet + ", " + nextTree.VolCfNetBark + ", " + nextTree.VolCfGrs + 
                            ", " + nextTree.VolTsGrs + ", " + nextTree.VolTsGrsBark + ", " + nextTree.OdWgtWood + ", " + nextTree.OdWgtBark + ", " + nextTree.OdWgtBranch + ", " +
                            nextTree.DryToGreen + ", " + nextTree.Tpa + ", " + nextTree.Dbh + ", " + nextTree.SpeciesGroup + ", " +
                            nextTree.IsSapling + ", " + nextTree.IsWoodlandSpecies + ", " + nextTree.IsCull + ", " + nextTree.DiamGroup +
                            ", " + merchValue + ", " + merchPct + ", " + chipValue + ", " + chipPct + ", " +
                            wood4Value + ", " + wood4Pct + ", " + wood5Value + ", " + wood5Pct + ", " + wood6Value + ", " + wood6Pct + ", '" +
                            nextTree.TreeType + "', " + nextTree.HarvestMethod.BiosumCategory + " )";
                            command.CommandText = SQLite.m_strSQL;
                            command.ExecuteNonQuery();
                        }
                        transaction.Commit();
                    }
                    catch (Exception e)
                    {
                        System.Windows.Forms.MessageBox.Show(e.Message);
                        transaction.Rollback();
                        frmMain.g_oUtils.WriteText(m_strDebugFile, "Processor.createTreeReconcilationTable ERROR " + System.DateTime.Now.ToString() + "\r\n");
                        frmMain.g_oUtils.WriteText(m_strDebugFile, "SQL: " + SQLite.m_strSQL + "\r\n");
                        frmMain.g_oUtils.WriteText(m_strDebugFile, "*********************************************" + "\r\n");
                    }
                    transaction.Dispose();
                    transaction = null;
                }
            }
            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.CreateTreeReconcilationTable END \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }
        }
        public int CreateOpcostInput(string p_strVariant, string p_strRxPackage)
        {
            int intReturnVal = -1;
            if (m_trees.Count < 1)
            {
                System.Text.StringBuilder sb = new System.Text.StringBuilder();
                sb.Append("No cut trees have been loaded for this scenario, variant, package combination. ");
                sb.Append("The OpCost input file cannot be created!\r\n");
                sb.Append($@"Review the log at {m_strDebugFile}.");
                System.Windows.MessageBox.Show(sb.ToString(),
                    "FIA Biosum", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error);
                return intReturnVal;
            }

            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.CreateSqliteOpcostInput BEGIN \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }

            if (SQLite.m_intError == 0)
            {

                // create opcost input table
                using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(m_strSqliteConnection)))
                {
                    conn.Open();
                    frmMain.g_oTables.m_oProcessor.CreateOpcostInputTable(SQLite, conn, m_strOpcostTableName);
                }

                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createOpcostInput: Read trees into opcost input - " + System.DateTime.Now.ToString() + "\r\n");

                System.Collections.Generic.IDictionary<string, opcostInput> dictOpcostInput =
                    new System.Collections.Generic.Dictionary<string, opcostInput>();

                foreach (tree nextTree in m_trees)
                {
                    opcostInput nextInput = null;
                    string strStand = nextTree.CondId + nextTree.RxPackage + nextTree.Rx + nextTree.RxCycle;
                    bool blnFound = dictOpcostInput.TryGetValue(strStand, out nextInput);
                    if (!blnFound)
                    {
                        nextInput = new opcostInput(nextTree.CondId, nextTree.Slope, nextTree.RxCycle, nextTree.RxPackage,
                                                    nextTree.Rx, nextTree.RxYear, nextTree.YardingDistance, nextTree.Elevation,
                                                    nextTree.HarvestMethod, nextTree.TravelTime, m_scenarioMoveInCost);
                        dictOpcostInput.Add(strStand, nextInput);
                    }

                    // All trees add their BaFracCutNumerator to the total, regardless of treeType
                    nextInput.TotalBaFracCutNumerator = nextInput.TotalBaFracCutNumerator + nextTree.BaFracCutNumerator;

                    // Metrics for brush cut trees
                    if (nextTree.TreeType == OpCostTreeType.BC)
                    {
                        nextInput.TotalBcTpa = nextInput.TotalBcTpa + nextTree.Tpa;
                        nextInput.PerAcBcVolCf = nextInput.PerAcBcVolCf + nextTree.BrushCutVolCfPa;
                    }

                    // Metrics for chip trees
                    else if (nextTree.TreeType == OpCostTreeType.CT)
                    {
                        nextInput.TpaCT = nextInput.TpaCT + nextTree.Tpa;
                        nextInput.ChipMerchVolCfPa = nextInput.ChipMerchVolCfPa + nextTree.MerchVolCfPa;
                        nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.TotalWtGtPa;
                        nextInput.ChipWtLbsPa = nextInput.ChipWtLbsPa + (nextTree.TotalWtGtPa * 2000);
                        nextInput.ChipMerchWtLbsPa = nextInput.ChipMerchWtLbsPa + (nextTree.MerchWtGtPa * 2000);
                        nextInput.TotalCTQmdPa = nextInput.TotalCTQmdPa + nextTree.QmdPa;
                    }

                    // Metrics for small log trees
                    else if (nextTree.TreeType == OpCostTreeType.SL)
                    {
                        nextInput.TpaSL = nextInput.TpaSL + nextTree.Tpa;
                        nextInput.SmLogMerchVolCfPa = nextInput.SmLogMerchVolCfPa + nextTree.MerchVolCfPa;
                        nextInput.SmLogWtGtPa = nextInput.SmLogWtGtPa + nextTree.TotalWtGtPa;
                        nextInput.SmLogWtLbsPa = nextInput.SmLogWtLbsPa + (nextTree.TotalWtGtPa * 2000);
                        nextInput.SmLogMerchWtLbsPa = nextInput.SmLogMerchWtLbsPa + (nextTree.MerchWtGtPa * 2000);
                        nextInput.TotalSmLogQmdPa = nextInput.TotalSmLogQmdPa + nextTree.QmdPa;
                    }

                    // Metrics for large log trees
                    else if (nextTree.TreeType == OpCostTreeType.LL)
                    {
                        nextInput.TpaLL = nextInput.TpaLL + nextTree.Tpa;
                        nextInput.LgLogMerchVolCfPa = nextInput.LgLogMerchVolCfPa + nextTree.MerchVolCfPa;
                        nextInput.LgLogVolCfPa = nextInput.LgLogVolCfPa + nextTree.TotalVolCfPa;
                        nextInput.LgLogWtGtPa = nextInput.LgLogWtGtPa + nextTree.TotalWtGtPa;
                        nextInput.LgLogWtLbsPa = nextInput.LgLogWtLbsPa + (nextTree.TotalWtGtPa * 2000);
                        nextInput.LgLogMerchWtLbsPa = nextInput.LgLogMerchWtLbsPa + (nextTree.MerchWtGtPa * 2000);
                        nextInput.TotalLgLogQmdPa = nextInput.TotalLgLogQmdPa + nextTree.QmdPa;
                    }

                    // NEW OPCost 10.2 Chip Feedstock Weight
                    CalculateChipFeedstockValues(ref nextInput, nextTree);
                }



                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createOpcostInput: Finished reading trees - " + System.DateTime.Now.ToString() + "\r\n");

                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createOpcostInput: Load Basal Area for all conditions from PRE_FVS_SUMMARY - " + System.DateTime.Now.ToString() + "\r\n");

                System.Collections.Generic.IDictionary<string, double> dictFvsPreBasalArea = this.LoadFvsPreBasalArea(p_strVariant, p_strRxPackage);

                if (dictFvsPreBasalArea.Keys.Count == 0)
                {
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createOpcostInput: NO BASAL AREA (BA) RECORDS FOUND IN PRE_FVS_SUMMARY TABLE!!   \r\n");
                }

                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createOpcostInput: Begin writing opcost input table - " + System.DateTime.Now.ToString() + "\r\n");
                long lngCount = 0;

                // This list triggers the warning message that pops after the rxPackage is processed
                System.Collections.Generic.IList<string> standsWithInvalidBaFrac = new System.Collections.Generic.List<string>();
                double maxBaFrac = 1.05;
                using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(m_strSqliteConnection)))
                {
                    conn.Open();
                    System.Data.SQLite.SQLiteTransaction transaction;
                    System.Data.SQLite.SQLiteCommand command = conn.CreateCommand();

                    // Start a local transaction
                    transaction = conn.BeginTransaction(System.Data.IsolationLevel.ReadCommitted);
                    // Assign transaction object for a pending local transaction
                    command.Transaction = transaction;

                    try
                    {
                        foreach (string key in dictOpcostInput.Keys)
                        {
                            opcostInput nextStand = dictOpcostInput[key];

                            // Some fields we wait to calculate until we have the totals
                            // *** BRUSH CUT ***
                            double dblBcAvgVolume = 0;

                            if (nextStand.TotalBcTpa > 0)
                            { dblBcAvgVolume = nextStand.PerAcBcVolCf / nextStand.TotalBcTpa; }

                            // *** CHIP TREES ***
                            double dblMeanMerchVolCT = 0;
                            if (nextStand.TpaCT > 0)
                            {
                                dblMeanMerchVolCT = nextStand.ChipMerchVolCfPa / nextStand.TpaCT;
                            }

                            // *** SMALL LOGS ***
                            // Apply OpCost value limits
                            if (nextStand.TpaSL > 0)
                            {
                                if (nextStand.TpaSL < nextStand.HarvestMethod.MinTpa)
                                {
                                    nextStand.TotalUnadjTpaSL = nextStand.TpaSL;
                                    nextStand.TpaSL = nextStand.HarvestMethod.MinTpa;
                                }
                                nextStand.SLMeanMerchVol = nextStand.SmLogMerchVolCfPa / nextStand.TpaSL;
                                if (nextStand.SLMeanMerchVol < nextStand.HarvestMethod.MinAvgTreeVolCf)
                                {
                                    nextStand.UnadjSLMeanMerchVol = nextStand.SLMeanMerchVol;
                                    nextStand.SLMeanMerchVol = nextStand.HarvestMethod.MinAvgTreeVolCf;
                                }
                            }

                            // *** LARGE LOGS ***
                            // Apply OpCost value limits
                            if (nextStand.TpaLL > 0)
                            {
                                if (nextStand.TpaLL < nextStand.HarvestMethod.MinTpa)
                                {
                                    nextStand.TotalUnadjTpaLL = nextStand.TpaLL;
                                    nextStand.TpaLL = nextStand.HarvestMethod.MinTpa;
                                }
                                nextStand.LLMeanMerchVol = nextStand.LgLogMerchVolCfPa / nextStand.TpaLL;
                                if (nextStand.LLMeanMerchVol < nextStand.HarvestMethod.MinAvgTreeVolCf)
                                {
                                    nextStand.UnadjLLMeanMerchVol = nextStand.LLMeanMerchVol;
                                    nextStand.LLMeanMerchVol = nextStand.HarvestMethod.MinAvgTreeVolCf;
                                }
                            }

                            // ** BA FRAC CUT (INTENSITY) **
                            if (dictFvsPreBasalArea.ContainsKey(nextStand.OpCostStand))
                    {
                        double dblBaFracCutDenominator = dictFvsPreBasalArea[nextStand.OpCostStand];
                        if (dblBaFracCutDenominator > 0)
                        {
                            double dblTestBaFracCut = nextStand.TotalBaFracCutNumerator / dblBaFracCutDenominator;
                            dblTestBaFracCut = Math.Round(dblTestBaFracCut, 2, MidpointRounding.AwayFromZero);
                                    if (dblTestBaFracCut > 0 &&
                                        dblTestBaFracCut <= maxBaFrac)
                                    {
                                        nextStand.BaFracCut = dblTestBaFracCut;
                                    }
                                    else if (dblTestBaFracCut == 0)
                                    {
                                        nextStand.BaFracCut = 0.01;
                                        frmMain.g_oUtils.WriteText(m_strDebugFile, "BA_FRAC_CUT --> INVALID VALUE: " + dblTestBaFracCut + " from opcost stand " + nextStand.OpCostStand + "\r\n");
                                    }
                                    else
                                    {
                                        nextStand.BaFracCut = 1.06;
                                        standsWithInvalidBaFrac.Add(nextStand.OpCostStand);
                                        frmMain.g_oUtils.WriteText(m_strDebugFile, "BA_FRAC_CUT --> INVALID VALUE: " + dblTestBaFracCut + " from opcost stand " + nextStand.OpCostStand + "\r\n");
                                    }
                        }
                        else
                        {
                            frmMain.g_oUtils.WriteText(m_strDebugFile, "BA_FRAC_CUT --> INVALID VALUE FOR PRE_FVS_SUMMARY.BA: " + dblBaFracCutDenominator + " from opcost stand " + nextStand.OpCostStand + "\r\n");
                        }
                    }
                    else
                    {
                        frmMain.g_oUtils.WriteText(m_strDebugFile, "BA_FRAC_CUT --> OPCOST STAND MISSING FROM PRE_FVS_SUMMARY TABLE: " + nextStand.OpCostStand + "\r\n");
                    }

                    SQLite.m_strSQL = "INSERT INTO " + m_strOpcostTableName + " " +
                    "(Stand, PercentSlope, OneWayYardingDistance, YearCostCalc, " +
                    "ProjectElevation, HarvestingSystem, ChipTPA, " +
                    "SmallLogTPA, LargeLogTPA," +
                    "BrushCutTPA, BrushCutAvgVol, RxPackage_Rx_RxCycle, biosum_cond_id, RxPackage, Rx, RxCycle, Move_In_Hours, " +
                    "Harvest_area, UnadjustedOneWayYardingDistance, UnadjustedSmallLogTPA,UnadjustedLargeLogTPA, " +
                    "ba_frac_cut, QMDin_SL, QMDin_LL, QMDin_CT, MeanMerchVol_ft3_CT, TotalMerchWtLbs_CT, TotalTreeWtLbs_CT," +
                    "MeanMerchVol_ft3_SL, TotalMerchWtLbs_SL, TotalTreeWtLbs_SL, MeanMerchVol_ft3_LL, TotalMerchWtLbs_LL, TotalTreeWtLbs_LL," +
                    "UnadjustedSmallLogTreesMeanMerchVol_ft3, UnadjustedLargeLogTreesMeanMerchVol_ft3, ChipFeedstockWeightLbs_CT, ChipFeedstockWeightLbs_SL," +
                    "ChipFeedstockWeightLbs_LL)" +
                    "VALUES ('" + nextStand.OpCostStand + "', " + nextStand.PercentSlope + ", " + nextStand.YardDist + ", '" + nextStand.RxYear + "', " +
                    nextStand.ProjectElev + ", '" + nextStand.HarvestMethod.Method + "', " + nextStand.TpaCT + ", " +
                    nextStand.TpaSL + ", " + nextStand.TpaLL + ", " + 
                    nextStand.TotalBcTpa + ", " + dblBcAvgVolume +
                    ",'" + nextStand.RxPackageRxRxCycle + "', '" + nextStand.CondId + "', '" + nextStand.RxPackage + "', '" +
                    nextStand.Rx + "', '" + nextStand.RxCycle + "', " + nextStand.MoveInHours + ", " +
                    nextStand.HarvestArea + ", " + nextStand.UnadjYardingDistance + ", " +
                    nextStand.TotalUnadjTpaSL + ", " + 
                    nextStand.TotalUnadjTpaLL + ", " +  nextStand.BaFracCut + ", " +
                    nextStand.QMD_SL + ", " + nextStand.QMD_LL + "," + nextStand.QMD_CT + "," + dblMeanMerchVolCT +
                    "," + nextStand.ChipMerchWtLbsPa + "," + nextStand.ChipWtLbsPa +
                    "," + nextStand.SLMeanMerchVol + "," + nextStand.SmLogMerchWtLbsPa + "," + nextStand.SmLogWtLbsPa +
                    "," + nextStand.LLMeanMerchVol + "," + nextStand.LgLogMerchWtLbsPa + "," + nextStand.LgLogWtLbsPa +
                    "," + nextStand.UnadjSLMeanMerchVol + "," + nextStand.UnadjLLMeanMerchVol + "," + nextStand.ChipFeedWtLbsCT +
                    "," + nextStand.ChipFeedWtLbsSL + "," + nextStand.ChipFeedWtLbsLL + " )";
                            command.CommandText = SQLite.m_strSQL;
                            command.ExecuteNonQuery();
                            lngCount++;
                            intReturnVal = 0;
                        }
                        transaction.Commit();
                    }
                    catch (Exception err)
                    {
                        SQLite.m_intError = -1;
                        System.Windows.Forms.MessageBox.Show(err.Message);
                        transaction.Rollback();
                        frmMain.g_oUtils.WriteText(m_strDebugFile, "Processor.createSqliteOpcostInput ERROR " + System.DateTime.Now.ToString() + "\r\n");
                        frmMain.g_oUtils.WriteText(m_strDebugFile, "SQL: " + SQLite.m_strSQL + "\r\n");
                        frmMain.g_oUtils.WriteText(m_strDebugFile, "*********************************************" + "\r\n");
                    }
                    transaction.Dispose();
                    transaction = null;
                    if (SQLite.m_intError < 0)
                    {
                        return SQLite.m_intError;
                    }
                }   // end using

                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
                {
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.createOpcostInput END \r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//INSERTED " + lngCount + " RECORDS: " + System.DateTime.Now.ToString() + "\r\n");
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
                }
                if (standsWithInvalidBaFrac.Count > 0)
                {
                    string strMessage = $@"{standsWithInvalidBaFrac.Count} stand(s) had a BA_FRAC > {maxBaFrac} indicating the cutting of >{maxBaFrac*100}% of the trees present. A list of the stands has been printed in the biosum_processor_debug.txt file. Something might be amiss -- click yes to continue with this absurd value or no to abort";
                    System.Windows.Forms.DialogResult res = System.Windows.Forms.MessageBox.Show(strMessage, "FIA Biosum", System.Windows.Forms.MessageBoxButtons.YesNo);
                    if (res != System.Windows.Forms.DialogResult.Yes)
                    {
                        intReturnVal = -1;
                    }
                }
                return intReturnVal;
            }
            return -1;
        }

        public int CreateTreeVolValWorkTable(string strDateTimeCreated)
        {
            int intReturnVal = -1;
            if (m_trees.Count < 1)
            {
                System.Windows.MessageBox.Show("No cut trees have been loaded for this scenario, variant, package combination. \r\n The tree vol val cannot be created",
                    "FIA Biosum", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error);
                return intReturnVal;
            }

            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.createTreeVolValWorkTable BEGIN \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }

            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(m_strSqliteConnection)))
            {
                conn.Open();
                // drop tree vol val work table (TreeVolValLowSlope) if it exists for next variant/package
                if (SQLite.TableExist(conn, m_strTvvTableName) == true)
                    SQLite.SqlNonQuery(conn, "DROP TABLE " + m_strTvvTableName);

                // create tree vol val work table (TreeVolValLowSlope); Re-use the sql from tree vol val but don't create the indexes
                SQLite.SqlNonQuery(conn, Tables.Processor.CreateTreeVolValSpeciesDiamGroupsTableSQL(m_strTvvTableName, false));
                
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createTreeVolValWorkTable: Read trees into tree vol val - " + System.DateTime.Now.ToString() + "\r\n");

                string strSeparator = "_";
                System.Collections.Generic.IDictionary<string, treeVolValInput> dictTvvInput = 
                    new System.Collections.Generic.Dictionary<string, treeVolValInput>();
                foreach (tree nextTree in m_trees)
                {                                        
                    treeVolValInput nextInput = null;
                    string strKey = nextTree.CondId + strSeparator + nextTree.RxCycle + strSeparator + nextTree.DiamGroup + strSeparator + nextTree.SpeciesGroup;
                    bool blnFound = dictTvvInput.TryGetValue(strKey, out nextInput);
                    if (!blnFound)
                    {
                        //calculate chipMktValPgt; Apply escalators according to rxCycle
                        double chipMktValPgt = Convert.ToDouble(nextTree.DbhDollarValuesItem.ChipsDollarPerCubicFootValue);
                        switch (nextTree.RxCycle)
                        {
                            case "2":
                                chipMktValPgt = chipMktValPgt * m_escalators.EnergyWoodRevCycle2;
                                break;
                            case "3":
                                chipMktValPgt = chipMktValPgt * m_escalators.EnergyWoodRevCycle3;
                                break;
                            case "4":
                                chipMktValPgt = chipMktValPgt * m_escalators.EnergyWoodRevCycle4;
                                break;
                        }
                        nextInput = new treeVolValInput(nextTree.CondId, nextTree.RxCycle, nextTree.RxPackage, nextTree.Rx,
                            nextTree.SpeciesGroup, nextTree.DiamGroup, chipMktValPgt, nextTree.HarvestMethod.BiosumCategory);
                        dictTvvInput.Add(strKey, nextInput);
                    }

                    // Metrics for brush cut trees
                    if (nextTree.TreeType == OpCostTreeType.BC)
                    {
                        nextInput.TotalBrushCutWtGtPa = nextInput.TotalBrushCutWtGtPa + nextTree.BrushCutWtGtPa;
                        nextInput.TotalBrushCutWtBdtPa = nextInput.TotalBrushCutWtBdtPa + nextTree.BrushCutWtBdtPa;
                        nextInput.TotalBrushCutVolCfPa = nextInput.TotalBrushCutVolCfPa + nextTree.BrushCutVolCfPa;
                        nextInput.StandResidueWtGtPa = nextInput.StandResidueWtGtPa + nextTree.BrushCutWtGtPa;
                        nextInput.StandResidueWtBdtPa = nextInput.StandResidueWtBdtPa + nextTree.BrushCutWtBdtPa;
                    }

                    //metrics for chip trees
                    else if (nextTree.TreeType == OpCostTreeType.CT)
                    {
                        if (nextTree.BiosumCategory == 1 || nextTree.BiosumCategory == 3)
                        {
                            // Only bole is chipped; nonMerch goes to stand residue
                            nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.MerchWoodVolCfPa + nextTree.MerchBarkVolCfPa;
                            nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.MerchWoodWtGtPa + nextTree.MerchBarkWtGtPa;
                            nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.MerchWoodWtBdtPa + nextTree.MerchBarkWtBdtPa;
                            nextInput.StandResidueWtGtPa = nextInput.StandResidueWtGtPa + nextTree.NonMerchWtGtPa;
                            nextInput.StandResidueWtBdtPa = nextInput.StandResidueWtBdtPa + nextTree.NonMerchWtBdtPa;
                        }
                        else
                        {
                            // Whole tree is chipped
                            nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.TotalVolCfPa;
                            nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.TotalWtGtPa;
                            nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.TotalWtBdtPa;
                        }
                    }

                    //metrics for small and large trees
                    else if (nextTree.TreeType == OpCostTreeType.SL || nextTree.TreeType == OpCostTreeType.LL)
                    {
                        double merchWoodRevEscalator = 1;
                        switch (nextTree.RxCycle)
                        {
                            case "2":
                                merchWoodRevEscalator = m_escalators.MerchWoodRevCycle2;
                                break;
                            case "3":
                                merchWoodRevEscalator = m_escalators.MerchWoodRevCycle3;
                                break;
                            case "4":
                                merchWoodRevEscalator = m_escalators.MerchWoodRevCycle4;
                                break;
                            default:
                                break;
                        }
                        if (nextTree.BiosumCategory == 1 || nextTree.BiosumCategory == 3 || nextTree.BiosumCategory == 5)
                        {
                            if (nextTree.IsCull)
                            {
                                // Only bole is chipped; nonMerch goes to stand residue
                                nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.MerchWoodVolCfPa + nextTree.MerchBarkVolCfPa;
                                nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.MerchWoodWtGtPa + nextTree.MerchBarkWtGtPa;
                                nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.MerchWoodWtBdtPa + nextTree.MerchBarkWtBdtPa;
                                nextInput.StandResidueWtGtPa = nextInput.StandResidueWtGtPa + nextTree.NonMerchWtGtPa;
                                nextInput.StandResidueWtBdtPa = nextInput.StandResidueWtBdtPa + nextTree.NonMerchWtBdtPa;
                            }
                            else
                            {
                                // Only bole is merch; nonMerch goes to stand residue
                                this.CalculateMerchValues(ref nextInput, nextTree, merchWoodRevEscalator);
                                nextInput.StandResidueWtGtPa = nextInput.StandResidueWtGtPa + nextTree.NonMerchWtGtPa;
                                nextInput.StandResidueWtBdtPa = nextInput.StandResidueWtBdtPa + nextTree.NonMerchWtBdtPa;
                            }
                        }
                        else if (nextTree.BiosumCategory == 2)
                        {
                            if (nextTree.IsCull)
                            {
                                // Whole tree is chipped
                                nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.TotalVolCfPa;
                                nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.TotalWtGtPa;
                                nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.TotalWtBdtPa;
                            }
                            else
                            {
                                // Bole is merch; nonMerch goes to chips
                                this.CalculateMerchValues(ref nextInput, nextTree, merchWoodRevEscalator);
                                nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.NonMerchVolCfPa;
                                nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.NonMerchWtGtPa;
                                nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.NonMerchWtBdtPa;
                            }
                        }
                        else if (nextTree.BiosumCategory == 4)
                        {
                            if (nextTree.TreeType == OpCostTreeType.SL)
                            {
                                if (nextTree.IsCull)
                                {
                                    // Entire tree is chipped
                                    nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.TotalVolCfPa;
                                    nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.TotalWtGtPa;
                                    nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.TotalWtBdtPa;
                                }
                                else
                                {
                                    // Bole is merch; nonMerch goes to chips
                                    this.CalculateMerchValues(ref nextInput, nextTree, merchWoodRevEscalator);
                                    nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.NonMerchVolCfPa;
                                    nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.NonMerchWtGtPa;
                                    nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.NonMerchWtBdtPa;
                                }
                            }
                            else if (nextTree.TreeType == OpCostTreeType.LL)
                            {
                                if (nextTree.IsCull)
                                {
                                    // Only bole is chipped; nonMerch goes to stand residue
                                    nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + nextTree.MerchWoodVolCfPa + nextTree.MerchBarkVolCfPa;
                                    nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + nextTree.MerchWoodWtGtPa + nextTree.MerchBarkWtGtPa;
                                    nextInput.ChipWtBdtPa = nextInput.ChipWtBdtPa + nextTree.MerchWoodWtBdtPa + nextTree.MerchBarkWtBdtPa;
                                    nextInput.StandResidueWtGtPa = nextInput.StandResidueWtGtPa + nextTree.NonMerchWtGtPa;
                                    nextInput.StandResidueWtBdtPa = nextInput.StandResidueWtBdtPa + nextTree.NonMerchWtBdtPa;
                                }
                                else
                                {
                                    // Bole is merch; nonMerch goes to stand residue
                                    this.CalculateMerchValues(ref nextInput, nextTree, merchWoodRevEscalator); 
                                    nextInput.StandResidueWtGtPa = nextInput.StandResidueWtGtPa + nextTree.NonMerchWtGtPa;
                                    nextInput.StandResidueWtBdtPa = nextInput.StandResidueWtBdtPa + nextTree.NonMerchWtBdtPa;
                                }
                            }
                        }
                    }
                }
                
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createTreeVolValWorkTable: Finished reading trees - " + System.DateTime.Now.ToString() + "\r\n");

                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "createTreeVolValWorkTable: Begin writing tree vol val table - " + System.DateTime.Now.ToString() + "\r\n");
                long lngCount =0;

                System.Collections.Generic.IList<string> lstSql = new System.Collections.Generic.List<string>();
                foreach (string key in dictTvvInput.Keys)
                {
                    treeVolValInput nextStand = dictTvvInput[key];
                    string strSQL = "INSERT INTO " + m_strTvvTableName + " " +
                    "(biosum_cond_id, rxpackage, rx, rxcycle, species_group, diam_group, " +
                    "chip_vol_cf, chip_wt_gt, chip_wt_bdt, chip_val_dpa, chip_mkt_val_pgt," +
                    "merch_wood_vol_cf, merch_bark_vol_cf, merch_wood_wt_gt, merch_bark_wt_gt," +
                    "merch_wood_wt_bdt, merch_bark_wt_bdt, merch_wood_val_dpa, " +
                    "bc_vol_cf, bc_wt_gt, bc_wt_bdt, stand_residue_wt_gt, stand_residue_wt_bdt, " +
                    "wood4_wood_vol_cf, wood4_bark_vol_cf, wood4_wood_wt_gt, wood4_bark_wt_gt, " +
                    "wood4_wood_wt_bdt, wood4_bark_wt_bdt, wood4_wood_val_dpa, wood5_wood_vol_cf," +
                    "wood5_bark_vol_cf, wood5_wood_wt_gt, wood5_bark_wt_gt, wood5_wood_wt_bdt," +
                    "wood5_bark_wt_bdt, wood5_wood_val_dpa, wood6_wood_vol_cf, wood6_bark_vol_cf," +
                    "wood6_wood_wt_gt, wood6_bark_wt_gt, wood6_wood_wt_bdt, wood6_bark_wt_bdt, wood6_wood_val_dpa," +
                    "biosum_harvest_method_category, DateTimeCreated, place_holder)" +
                    "VALUES ('" + nextStand.CondId + "', '" + nextStand.RxPackage + "', '" + nextStand.Rx + "', '" +
                    nextStand.RxCycle + "', " + nextStand.SpeciesGroup + ", " + nextStand.DiamGroup + ", " +
                    nextStand.ChipVolCfPa + ", " + nextStand.ChipWtGtPa + ", " + nextStand.ChipWtBdtPa + ", " + (nextStand.ChipWtGtPa * nextStand.ChipMktValPgt) +
                    ", " + nextStand.ChipMktValPgt + ", " + nextStand.TotalMerchWoodVolCfPa + ", " + nextStand.TotalMerchBarkVolCfPa + 
                    ", " + nextStand.TotalMerchWoodWtGtPa + ", " + nextStand.TotalMerchBarkWtGtPa + ", " + nextStand.TotalMerchWoodWtBdtPa + 
                    ", " + nextStand.TotalMerchBarkWtBdtPa + ", " + nextStand.TotalMerchWoodValDpa +
                    ", " + nextStand.TotalBrushCutVolCfPa + "," + nextStand.TotalBrushCutWtGtPa + ", " + nextStand.TotalBrushCutWtBdtPa + 
                    ", " + nextStand.StandResidueWtGtPa + ", " + nextStand.StandResidueWtBdtPa + ", " + nextStand.TotalWood4WoodVolCfPa + ", " +
                    nextStand.TotalWood4BarkVolCfPa + ", " + nextStand.TotalWood4WoodWtGtPa + ", " + nextStand.TotalWood4BarkWtGtPa + ", " + 
                    nextStand.TotalWood4WoodWtBdtPa + ", " + nextStand.TotalWood4BarkWtBdtPa + ", " +
                    nextStand.TotalWood4WoodValDpa + ", " + nextStand.TotalWood5WoodVolCfPa + ", " + nextStand.TotalWood5BarkVolCfPa + ", " + 
                    nextStand.TotalWood5WoodWtGtPa + ", " + nextStand.TotalWood5BarkWtGtPa + ", " + nextStand.TotalWood5WoodWtBdtPa + ", " +
                    nextStand.TotalWood5BarkWtBdtPa + ", " + nextStand.TotalWood5WoodValDpa + ", " + nextStand.TotalWood6WoodVolCfPa + ", "  +
                    nextStand.TotalWood6BarkVolCfPa + ", " + nextStand.TotalWood6WoodWtGtPa + ", " + nextStand.TotalWood6BarkWtGtPa + ", " + 
                    nextStand.TotalWood6WoodWtBdtPa + ", " + nextStand.TotalWood6BarkWtBdtPa + ", " + nextStand.TotalWood6WoodValDpa + ", " + 
                    nextStand.HarvestMethodCategory + ", '" + strDateTimeCreated + "', 'N')";
                    lstSql.Add(strSQL);
                }

                //Note: Wrapping this in a transaction made it MUCH faster!!
                SQLite.m_Command = conn.CreateCommand();
                using (SQLite.m_Transaction = conn.BeginTransaction())
                {
                    SQLite.m_Command.Transaction = SQLite.m_Transaction;
                    foreach (var item in lstSql)
                    {
                        SQLite.SqlNonQuery(conn, item);
                        if (SQLite.m_intError != 0) break;
                        lngCount++;
                    }
                    SQLite.m_Transaction.Commit();
                }
                
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
                    frmMain.g_oUtils.WriteText(m_strDebugFile, "END createTreeVolValWorkTable INSERTED " + lngCount + " RECORDS: " + System.DateTime.Now.ToString() + "\r\n");

                intReturnVal = 0;
            }
            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//Processor.createTreeVolValWorkTable \r\n");
                frmMain.g_oUtils.WriteText(m_strDebugFile, "//\r\n");
            }

            return intReturnVal;
        }
        private void CalculateMerchValues(ref treeVolValInput nextInput, tree nextTree, double merchWoodRevEscalator)
        {
            double merchPct = Convert.ToDouble(nextTree.DbhDollarValuesItem.MerchPercent)/100;
            double merchValue = Convert.ToDouble(nextTree.DbhDollarValuesItem.MerchDollarPerCubicFootValue);
            double wood4Pct = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood4Percent)/100;
            double wood4Value = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood4DollarPerCubicFootValue);
            double wood5Pct = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood5Percent)/100;
            double wood5Value = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood5DollarPerCubicFootValue);
            double wood6Pct = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood6Percent)/100;
            double wood6Value = Convert.ToDouble(nextTree.DbhDollarValuesItem.Wood6DollarPerCubicFootValue);
            double chipPct = Convert.ToDouble(nextTree.DbhDollarValuesItem.ChipPercent) / 100;

            nextInput.TotalMerchWoodVolCfPa = nextInput.TotalMerchWoodVolCfPa + (nextTree.MerchWoodVolCfPa * merchPct);
            nextInput.TotalMerchBarkVolCfPa = nextInput.TotalMerchBarkVolCfPa + (nextTree.MerchBarkVolCfPa * merchPct);
            nextInput.TotalMerchWoodWtGtPa = nextInput.TotalMerchWoodWtGtPa + (nextTree.MerchWoodWtGtPa * merchPct);
            nextInput.TotalMerchBarkWtGtPa = nextInput.TotalMerchBarkWtGtPa + (nextTree.MerchBarkWtGtPa * merchPct);
            nextInput.TotalMerchWoodWtBdtPa = nextInput.TotalMerchWoodWtBdtPa + (nextTree.MerchWoodWtBdtPa * merchPct);
            nextInput.TotalMerchBarkWtBdtPa = nextInput.TotalMerchBarkWtBdtPa + (nextTree.MerchBarkWtBdtPa * merchPct);
            nextInput.TotalMerchWoodValDpa = nextInput.TotalMerchWoodValDpa +
                (nextTree.MerchWoodVolCfPa * merchPct * merchValue * merchWoodRevEscalator);
            nextInput.TotalWood4WoodVolCfPa = nextInput.TotalWood4WoodVolCfPa + (nextTree.MerchWoodVolCfPa * wood4Pct);
            nextInput.TotalWood4BarkVolCfPa = nextInput.TotalWood4BarkVolCfPa + (nextTree.MerchBarkVolCfPa * wood4Pct);
            nextInput.TotalWood4WoodWtGtPa = nextInput.TotalWood4WoodWtGtPa + (nextTree.MerchWoodWtGtPa * wood4Pct);
            nextInput.TotalWood4BarkWtGtPa = nextInput.TotalWood4BarkWtGtPa + (nextTree.MerchBarkWtGtPa * wood4Pct);
            nextInput.TotalWood4WoodWtBdtPa = nextInput.TotalWood4WoodWtBdtPa + (nextTree.MerchWoodWtBdtPa * wood4Pct);
            nextInput.TotalWood4BarkWtBdtPa = nextInput.TotalWood4BarkWtBdtPa + (nextTree.MerchBarkWtBdtPa * wood4Pct);
            nextInput.TotalWood4WoodValDpa = nextInput.TotalWood4WoodValDpa +
                (nextTree.MerchWoodVolCfPa * wood4Pct * wood4Value * merchWoodRevEscalator);
            nextInput.TotalWood5WoodVolCfPa = nextInput.TotalWood5WoodVolCfPa + (nextTree.MerchWoodVolCfPa * wood5Pct);
            nextInput.TotalWood5BarkVolCfPa = nextInput.TotalWood5BarkVolCfPa + (nextTree.MerchBarkVolCfPa * wood5Pct);
            nextInput.TotalWood5WoodWtGtPa = nextInput.TotalWood5WoodWtGtPa + (nextTree.MerchWoodWtGtPa * wood5Pct);
            nextInput.TotalWood5BarkWtGtPa = nextInput.TotalWood5BarkWtGtPa + (nextTree.MerchBarkWtGtPa * wood5Pct);
            nextInput.TotalWood5WoodWtBdtPa = nextInput.TotalWood5WoodWtBdtPa + (nextTree.MerchWoodWtBdtPa * wood5Pct);
            nextInput.TotalWood5BarkWtBdtPa = nextInput.TotalWood5BarkWtBdtPa + (nextTree.MerchBarkWtBdtPa * wood5Pct);
            nextInput.TotalWood5WoodValDpa = nextInput.TotalWood5WoodValDpa +
                (nextTree.MerchWoodVolCfPa * wood5Pct * wood5Value * merchWoodRevEscalator);
            nextInput.TotalWood6WoodVolCfPa = nextInput.TotalWood6WoodVolCfPa + (nextTree.MerchWoodVolCfPa * wood6Pct);
            nextInput.TotalWood6BarkVolCfPa = nextInput.TotalWood6BarkVolCfPa + (nextTree.MerchBarkVolCfPa * wood6Pct);
            nextInput.TotalWood6WoodWtGtPa = nextInput.TotalWood6WoodWtGtPa + (nextTree.MerchWoodWtGtPa * wood6Pct);
            nextInput.TotalWood6BarkWtGtPa = nextInput.TotalWood6BarkWtGtPa + (nextTree.MerchBarkWtGtPa * wood6Pct);
            nextInput.TotalWood6WoodWtBdtPa = nextInput.TotalWood6WoodWtBdtPa + (nextTree.MerchWoodWtBdtPa * wood6Pct);
            nextInput.TotalWood6BarkWtBdtPa = nextInput.TotalWood6BarkWtBdtPa + (nextTree.MerchBarkWtBdtPa * wood6Pct);
            nextInput.TotalWood6WoodValDpa = nextInput.TotalWood6WoodValDpa +
                (nextTree.MerchWoodVolCfPa * wood6Pct * wood6Value * merchWoodRevEscalator);
            nextInput.ChipVolCfPa = nextInput.ChipVolCfPa + ((nextTree.MerchWoodVolCfPa + nextTree.MerchBarkVolCfPa) * chipPct);
            nextInput.ChipWtGtPa = nextInput.ChipWtGtPa + ((nextTree.MerchWoodWtGtPa + nextTree.MerchBarkWtGtPa) * chipPct);
            nextInput.ChipWtBdtPa= nextInput.ChipWtBdtPa + ((nextTree.MerchWoodWtBdtPa + nextTree.MerchBarkWtBdtPa) * chipPct);
        }
        private void CalculateChipFeedstockValues(ref opcostInput nextInput, tree nextTree)
        {
            double chipPct = Convert.ToDouble(nextTree.DbhDollarValuesItem.ChipPercent) / 100;
            if (nextTree.TreeType == OpCostTreeType.CT)
            {
                if (nextTree.HarvestMethod.BiosumCategory == 1 || nextTree.HarvestMethod.BiosumCategory == 3)
                {
                    // Only bole is chipped
                    nextInput.ChipFeedWtLbsCT = nextInput.ChipFeedWtLbsCT + (nextTree.MerchWtGtPa * 2000);
                }
                else if (nextTree.HarvestMethod.BiosumCategory == 2 || nextTree.HarvestMethod.BiosumCategory == 4 ||
                    nextTree.HarvestMethod.BiosumCategory == 5)
                {
                    // Bole + T&Ls are chipped
                    nextInput.ChipFeedWtLbsCT = nextInput.ChipFeedWtLbsCT + (nextTree.TotalWtGtPa * 2000);
                }
            }
            else if (nextTree.TreeType == OpCostTreeType.SL)
            {
                if (nextTree.HarvestMethod.BiosumCategory == 1 || nextTree.HarvestMethod.BiosumCategory == 3 ||
                    nextTree.HarvestMethod.BiosumCategory == 5)
                {
                    // Only bole is chipped
                    if (nextTree.IsCull)
                    {
                        nextInput.ChipFeedWtLbsSL = nextInput.ChipFeedWtLbsSL + (nextTree.MerchWtGtPa * 2000);
                    }
                    else
                    {
                        nextInput.ChipFeedWtLbsSL = nextInput.ChipFeedWtLbsSL + (nextTree.MerchWtGtPa * 2000 * chipPct);
                    }
                }
                else if (nextTree.HarvestMethod.BiosumCategory == 2 || nextTree.HarvestMethod.BiosumCategory == 4)
                {
                    // Bole + T&Ls are chipped
                    if (nextTree.IsCull)
                    {
                        nextInput.ChipFeedWtLbsSL = nextInput.ChipFeedWtLbsSL + (nextTree.TotalWtGtPa * 2000);
                    }
                    else
                    {
                        nextInput.ChipFeedWtLbsSL = nextInput.ChipFeedWtLbsSL + (nextTree.MerchWtGtPa * 2000 * chipPct) + (nextTree.NonMerchWtGtPa * 2000);
                    }
                }
            }
            else if (nextTree.TreeType == OpCostTreeType.LL)
            {
                if (nextTree.HarvestMethod.BiosumCategory == 1 || nextTree.HarvestMethod.BiosumCategory == 3 ||
                    nextTree.HarvestMethod.BiosumCategory == 4 || nextTree.HarvestMethod.BiosumCategory == 5)
                {
                    // Only bole is chipped
                    if (nextTree.IsCull)
                    {
                        nextInput.ChipFeedWtLbsLL = nextInput.ChipFeedWtLbsLL + (nextTree.MerchWtGtPa * 2000);
                    }
                    else
                    {
                        nextInput.ChipFeedWtLbsLL = nextInput.ChipFeedWtLbsLL + (nextTree.MerchWtGtPa * 2000 * chipPct);
                    }
                }
                else if (nextTree.HarvestMethod.BiosumCategory == 2 )
                {
                    // Bole + T&Ls are chipped
                    if (nextTree.IsCull)
                    {
                        nextInput.ChipFeedWtLbsLL = nextInput.ChipFeedWtLbsLL + (nextTree.TotalWtGtPa * 2000);
                    }
                    else
                    {
                        nextInput.ChipFeedWtLbsLL = nextInput.ChipFeedWtLbsLL + (nextTree.MerchWtGtPa * 2000 * chipPct) + (nextTree.NonMerchWtGtPa * 2000);
                    }
                }
            }
        }

        private System.Collections.Generic.List<treeDiamGroup> LoadTreeDiamGroups()
        {
            System.Collections.Generic.List<treeDiamGroup> listDiamGroups = new System.Collections.Generic.List<treeDiamGroup>();
            if (SQLite.m_intError == 0)
            {
                string strSQL = "SELECT * FROM definitions." + Tables.ProcessorScenarioRuleDefinitions.DefaultTreeDiamGroupsTableName +
                    " WHERE UPPER(TRIM(scenario_id))='" + m_strScenarioId.Trim().ToUpper() + "'";
                SQLite.SqlQueryReader(SQLite.m_Connection, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    while (SQLite.m_DataReader.Read())
                    {
                        int intDiamGroup = Convert.ToInt32(SQLite.m_DataReader["diam_group"]);
                        double dblMinDiam = Convert.ToDouble(SQLite.m_DataReader["min_diam"]);
                        double dblMaxDiam = Convert.ToDouble(SQLite.m_DataReader["max_diam"]);
                        listDiamGroups.Add(new treeDiamGroup(intDiamGroup, dblMinDiam, dblMaxDiam));
                    }
                    SQLite.m_DataReader.Close();
                }
            }
            return listDiamGroups;
        }

        private System.Collections.Generic.IDictionary<String, treeSpecies> LoadTreeSpecies(string p_strTreeSpeciesTableName)
        {
            System.Collections.Generic.IDictionary<String, treeSpecies> dictTreeSpecies = 
                new System.Collections.Generic.Dictionary<String, treeSpecies>();
                string strSQL = "SELECT DISTINCT s.SPCD, s.SPECIES_GROUP, f.Dry_to_Green, f.WOODLAND_YN," +
                        "f.wdldMerchWoodPct, f.wdldMerchBarkPct, f.wdldBranchesPct FROM " +
                         p_strTreeSpeciesTableName + " t, " +
                         Tables.ProcessorScenarioRuleDefinitions.DefaultTreeSpeciesGroupsListTableName + " s, " +
                         Tables.ProcessorScenarioRun.DefaultFiaTreeSpeciesRefTableName + " f " +
                         "WHERE t.spcd = s.spcd AND t.spcd = f.spcd and f.spcd = s.spcd " +
                         "AND S.SPCD IS NOT NULL AND S.SPECIES_GROUP IS NOT NULL " +
                         "AND TRIM(UPPER(S.scenario_id)) = '" + m_strScenarioId.Trim().ToUpper() + "' " +
                         "GROUP BY s.SPCD, s.SPECIES_GROUP, f.Dry_to_Green, f.WOODLAND_YN," +
                         "f.wdldMerchWoodPct, f.wdldMerchBarkPct, f.wdldBranchesPct";
                SQLite.SqlQueryReader(SQLite.m_Connection, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    while (SQLite.m_DataReader.Read())
                    {
                        string strSpCd = Convert.ToString(SQLite.m_DataReader["SPCD"]).Trim();
                        if (dictTreeSpecies.ContainsKey(strSpCd))
                        {
                            System.Windows.Forms.MessageBox.Show("The fia_tree_species_ref table contains duplicate entries for spcd " + 
                                strSpCd + ". Please resolve this issue before running Processor.",
                                "FIA Biosum", System.Windows.Forms.MessageBoxButtons.OK, 
                                System.Windows.Forms.MessageBoxIcon.Error);
                            return null;
                        }
                        int intSpcGroup = Convert.ToInt32(SQLite.m_DataReader["SPECIES_GROUP"]);
                        double dblDryToGreen = Convert.ToDouble(SQLite.m_DataReader["Dry_to_Green"]);
                        string strIsWoodlandSpecies = Convert.ToString(SQLite.m_DataReader["WOODLAND_YN"]).Trim();
                        bool isWoodlandSpecies = false;
                        if (strIsWoodlandSpecies == "Y")
                        {
                            isWoodlandSpecies = true;
                        }
                        int intWdldMerchWoodPct = Convert.ToInt32(SQLite.m_DataReader["wdldMerchWoodPct"]);
                        int intWdldMerchBarkPct = Convert.ToInt32(SQLite.m_DataReader["wdldMerchBarkPct"]);
                        int intWdldBranchesPct = Convert.ToInt32(SQLite.m_DataReader["wdldBranchesPct"]);

                        treeSpecies nextTreeSpecies = new treeSpecies(strSpCd, intSpcGroup, dblDryToGreen, isWoodlandSpecies,
                            intWdldMerchWoodPct, intWdldMerchBarkPct, intWdldBranchesPct);
                        dictTreeSpecies.Add(strSpCd, nextTreeSpecies);
                    }
                }
            return dictTreeSpecies;
        }

        ///<summary>
        /// Loads scenario_tree_species_diam_dollar_values into a reference dictionary
        /// The composite key is intDiamGroup + "|" + intSpcGroup
        /// The value is a speciesDiamValue object
        ///</summary> 
        private System.Collections.Generic.IDictionary<String, ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem> LoadSpeciesDiamValues()
        {
            System.Collections.Generic.IDictionary<String, ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem> dictSpeciesDiamValues = 
                new System.Collections.Generic.Dictionary<String, ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem>();

            for (int i = 0; i < m_speciesDiamValueCollection.Count; i++)
            {
                ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem nextItem = m_speciesDiamValueCollection.Item(i);
                string strKey = nextItem.DiameterGroupId + "|" + nextItem.SpeciesGroupId;
                dictSpeciesDiamValues.Add(strKey, nextItem);
            }
            return dictSpeciesDiamValues;
        }

        private System.Collections.Generic.IDictionary<String, prescription> LoadPrescriptions(string p_strRxDatabase, string p_strRxTable)
        {
            if (m_harvestMethodList == null || m_harvestMethodList.Count == 0)
            {
                System.Windows.Forms.MessageBox.Show("Harvest methods must be loaded before loading prescriptions", "FIA Biosum", 
                    System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
            
            System.Collections.Generic.IDictionary<String, prescription> dictPrescriptions = 
                new System.Collections.Generic.Dictionary<String, prescription>();
                if (SQLite.m_intError == 0)
                {
                    string strSQL = "SELECT * FROM " + p_strRxTable;
                using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(p_strRxDatabase)))
                {
                    conn.Open();
                    SQLite.SqlQueryReader(conn, strSQL);
                    if (SQLite.m_DataReader.HasRows)
                    {
                        while (SQLite.m_DataReader.Read())
                        {
                            string strRx = Convert.ToString(SQLite.m_DataReader["rx"]).Trim();
                            string strHarvestMethodLowSlope = Convert.ToString(SQLite.m_DataReader["HarvestMethodLowSlope"]).Trim();
                            string strHarvestMethodSteepSlope = Convert.ToString(SQLite.m_DataReader["HarvestMethodSteepSlope"]).Trim();
                            harvestMethod objHarvestMethodLowSlope = null;
                            harvestMethod objHarvestMethodSteepSlope = null;
                            foreach (harvestMethod nextMethod in m_harvestMethodList)
                            {
                                if (nextMethod.Method.Equals(strHarvestMethodLowSlope) && !nextMethod.SteepSlope)
                                {
                                    objHarvestMethodLowSlope = nextMethod;
                                }
                                else if (nextMethod.Method.Equals(strHarvestMethodSteepSlope) && nextMethod.SteepSlope)
                                {
                                    objHarvestMethodSteepSlope = nextMethod;
                                }
                            }

                            dictPrescriptions.Add(strRx, new prescription(strRx, objHarvestMethodLowSlope, objHarvestMethodSteepSlope));
                        }
                    }
                } 
            }
            return dictPrescriptions;
        }

        private scenarioHarvestMethod LoadScenarioHarvestMethod(string p_scenario)
        {
            if (m_harvestMethodList == null || m_harvestMethodList.Count == 0)
            {
                System.Windows.Forms.MessageBox.Show("Harvest methods must be loaded before loading scenario harvest methods", "FIA Biosum",
                    System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
            
            scenarioHarvestMethod returnVariables = null;
            if (SQLite.m_intError == 0)
            {
                string strSQL = "SELECT * FROM definitions." + Tables.ProcessorScenarioRuleDefinitions.DefaultHarvestMethodTableName +
                                " WHERE UPPER(TRIM(scenario_id)) = '" + p_scenario.Trim().ToUpper() + "'";
                SQLite.SqlQueryReader(SQLite.m_Connection, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    // We should only have one record
                    SQLite.m_DataReader.Read();
                    string strHarvestMethodLowSlope = Convert.ToString(SQLite.m_DataReader["HarvestMethodLowSlope"]).Trim();
                    double dblMinChipDbh = Convert.ToDouble(SQLite.m_DataReader["min_chip_dbh"]);
                    double dblMinSmallLogDbh = Convert.ToDouble(SQLite.m_DataReader["min_sm_log_dbh"]);
                    double dblMinLgLogDbh = Convert.ToDouble(SQLite.m_DataReader["min_lg_log_dbh"]);
                    int intMinSlopePct = Convert.ToInt32(SQLite.m_DataReader["SteepSlope"]);
                    double dblMinDbhSteepSlope = Convert.ToDouble(SQLite.m_DataReader["min_dbh_steep_slope"]);
                    string strHarvestMethodSelection = Convert.ToString(SQLite.m_DataReader["HarvestMethodSelection"]).Trim();
                    HarvestMethodSelection objHarvestMethodSelection = HarvestMethodSelection.RX;
                    if (strHarvestMethodSelection.Equals(HarvestMethodSelection.LOWEST_COST.Value))
                    {
                        objHarvestMethodSelection = HarvestMethodSelection.LOWEST_COST;
                    }
                    else if (strHarvestMethodSelection.Equals(HarvestMethodSelection.SELECTED.Value))
                    {
                      objHarvestMethodSelection = HarvestMethodSelection.SELECTED;
                    }
                    string strHarvestMethodSteepSlope = Convert.ToString(SQLite.m_DataReader["HarvestMethodSteepSlope"]).Trim();
                    int intSaplingMerchAsPercentOfTotalVol = Convert.ToInt16(SQLite.m_DataReader["SaplingMerchAsPercentOfTotalVol"]);
                    int intCullPctThreshold = Convert.ToInt16(SQLite.m_DataReader["CullPctThreshold"]);
                    harvestMethod objHarvestMethodLowSlope = null;
                    harvestMethod objHarvestMethodSteepSlope = null;
                    foreach (harvestMethod nextMethod in m_harvestMethodList)
                    {
                        if (nextMethod.Method.Equals(strHarvestMethodLowSlope) && !nextMethod.SteepSlope)
                        {
                            objHarvestMethodLowSlope = nextMethod;
                        }
                        else if (nextMethod.Method.Equals(strHarvestMethodSteepSlope) && nextMethod.SteepSlope)
                        {
                            objHarvestMethodSteepSlope = nextMethod;
                        }
                    }
                    returnVariables = new scenarioHarvestMethod(dblMinChipDbh, dblMinSmallLogDbh, dblMinLgLogDbh,
                        intMinSlopePct, dblMinDbhSteepSlope,
                        objHarvestMethodLowSlope, objHarvestMethodSteepSlope,
                        intSaplingMerchAsPercentOfTotalVol, intCullPctThreshold, objHarvestMethodSelection);
                }
                SQLite.m_DataReader.Close();
            }
            return returnVariables;
        }

        private scenarioMoveInCost LoadScenarioMoveInCost(string p_scenario)
        {
            scenarioMoveInCost returnVariables = null;
            if (SQLite.m_intError == 0)
            {
                string strSQL = "SELECT * FROM " + Tables.ProcessorScenarioRuleDefinitions.DefaultMoveInCostsTableName +
                                " WHERE UPPER(TRIM(scenario_id)) = '" + p_scenario.Trim().ToUpper() + "'";
                SQLite.SqlQueryReader(SQLite.m_Connection, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    // We should only have one record
                    SQLite.m_DataReader.Read();
                    double dblYardDistThreshold = Convert.ToDouble(SQLite.m_DataReader["yard_dist_threshold"]);
                    double dblAssumedHarvestAreaAc = Convert.ToDouble(SQLite.m_DataReader["assumed_harvest_area_ac"]);
                    double dblMoveInTimeMultiplier = Convert.ToDouble(SQLite.m_DataReader["move_in_time_multiplier"]);
                    double dblMoveInHoursAddend = Convert.ToDouble(SQLite.m_DataReader["move_in_hours_addend"]);
                    returnVariables = new scenarioMoveInCost(dblYardDistThreshold, dblAssumedHarvestAreaAc,
                                                             dblMoveInTimeMultiplier, dblMoveInHoursAddend);
                    SQLite.m_DataReader.Close();
                }
            }

            return returnVariables;
        }

        public Escalators LoadEscalators()
        {
            Escalators returnEscalators = null;
            if (SQLite.m_intError == 0)
            {
                string strSQL = "SELECT * FROM definitions." +
                                Tables.ProcessorScenarioRuleDefinitions.DefaultCostRevenueEscalatorsTableName +
                                " WHERE UPPER(TRIM(scenario_id)) = '" + m_strScenarioId.Trim().ToUpper() + "'";
                SQLite.SqlQueryReader(SQLite.m_Connection, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    // We should only have one record
                    SQLite.m_DataReader.Read();
                    double dblEnergyWoodRevCycle2 = Convert.ToDouble(SQLite.m_DataReader["EscalatorEnergyWoodRevenue_Cycle2"]);
                    double dblEnergyWoodRevCycle3 = Convert.ToDouble(SQLite.m_DataReader["EscalatorEnergyWoodRevenue_Cycle3"]);
                    double dblEnergyWoodRevCycle4 = Convert.ToDouble(SQLite.m_DataReader["EscalatorEnergyWoodRevenue_Cycle4"]);
                    double dblMerchWoodRevCycle2 = Convert.ToDouble(SQLite.m_DataReader["EscalatorMerchWoodRevenue_Cycle2"]);
                    double dblMerchWoodRevCycle3 = Convert.ToDouble(SQLite.m_DataReader["EscalatorMerchWoodRevenue_Cycle3"]);
                    double dblMerchWoodRevCycle4 = Convert.ToDouble(SQLite.m_DataReader["EscalatorMerchWoodRevenue_Cycle4"]);
                    double dblOperatingCostsCycle2 = Convert.ToDouble(SQLite.m_DataReader["EscalatorOperatingCosts_Cycle2"]);
                    double dblOperatingCostsCycle3 = Convert.ToDouble(SQLite.m_DataReader["EscalatorOperatingCosts_Cycle3"]);
                    double dblOperatingCostsCycle4 = Convert.ToDouble(SQLite.m_DataReader["EscalatorOperatingCosts_Cycle4"]);
                    returnEscalators = new Escalators(dblEnergyWoodRevCycle2, dblEnergyWoodRevCycle3, dblEnergyWoodRevCycle4,
                                                      dblMerchWoodRevCycle2, dblMerchWoodRevCycle3, dblMerchWoodRevCycle4,
                                                      dblOperatingCostsCycle2, dblOperatingCostsCycle3, dblOperatingCostsCycle4);
                }
                SQLite.m_DataReader.Close();
            }
            return returnEscalators;
        }

        private System.Collections.Generic.IList<harvestMethod> LoadHarvestMethods(string p_strDatabase, string p_strRefHarvestMethodTableName)
        {
            System.Collections.Generic.IList<harvestMethod> harvestMethodList = null;

            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(SQLite.GetConnectionString(p_strDatabase)))
            {
                conn.Open();
                string strSQL = "SELECT * FROM " + p_strRefHarvestMethodTableName;
                SQLite.SqlQueryReader(conn, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    harvestMethodList = new System.Collections.Generic.List<harvestMethod>();
                    while (SQLite.m_DataReader.Read())
                    {
                        string strSteepYN = Convert.ToString(SQLite.m_DataReader["STEEP_YN"]).Trim();
                        bool blnSteep = false;
                        if (strSteepYN.Equals("Y"))
                        { blnSteep = true; }
                        string strMethod = Convert.ToString(SQLite.m_DataReader["Method"]).Trim();
                        int intBiosumCategory = Convert.ToInt16(SQLite.m_DataReader["biosum_category"]);
                        double dblMinTpa = Convert.ToDouble(SQLite.m_DataReader["min_tpa"]);
                        double dblMinYardDistanceFt = Convert.ToDouble(SQLite.m_DataReader["min_yard_distance_ft"]);
                        double dblMinAvgTreeVolCf = Convert.ToDouble(SQLite.m_DataReader["min_avg_tree_vol_cf"]);
                        harvestMethod newMethod = new harvestMethod(blnSteep, strMethod, intBiosumCategory, dblMinTpa,
                            dblMinYardDistanceFt, dblMinAvgTreeVolCf);
                        harvestMethodList.Add(newMethod);
                    }
                }
            }
            return harvestMethodList;
        }
        
        private OpCostTreeType ChooseOpCostTreeType(tree p_tree)
        {
            OpCostTreeType returnType = OpCostTreeType.None;

            if (p_tree.Dbh < m_scenarioHarvestMethod.MinChipDbh)
            {
                returnType = OpCostTreeType.BC;
            }
            else if (p_tree.Slope >= m_scenarioHarvestMethod.SteepSlopePct && 
                     p_tree.Dbh < m_scenarioHarvestMethod.MinDbhSteepSlope)
            {
                returnType = OpCostTreeType.BC;
            }
            else if (p_tree.Dbh >= m_scenarioHarvestMethod.MinChipDbh && 
                     p_tree.Dbh < m_scenarioHarvestMethod.MinSmallLogDbh)
            {
                returnType = OpCostTreeType.CT;
            }
            else if (p_tree.Dbh >= m_scenarioHarvestMethod.MinSmallLogDbh &&
                     p_tree.Dbh < m_scenarioHarvestMethod.MinLargeLogDbh)
            {
                returnType = OpCostTreeType.SL;
            }
            else if (p_tree.Dbh >= m_scenarioHarvestMethod.MinLargeLogDbh)
            {
                returnType = OpCostTreeType.LL;
            }

            return returnType;
        }

        private void CalculateVolumeAndWeight(System.Collections.Generic.IDictionary<string, treeSpecies> dictTreeSpecies,
            tree p_tree)
        {
            treeSpecies foundSpecies = dictTreeSpecies[p_tree.SpCd];
            //merchWoodVolCfPa, merchBarkVolCfPa 
            if (p_tree.IsWoodlandSpecies)
            {
                p_tree.MerchWoodVolCfPa = (p_tree.DryBioAg *
                    (foundSpecies.WdldMerchWoodPct / 100) * p_tree.Tpa) / p_tree.OdWgtWood;
                p_tree.MerchBarkVolCfPa = (p_tree.DryBioAg *
                    (foundSpecies.WdldMerchBarkPct / 100) * p_tree.Tpa) / p_tree.OdWgtBark;
            }
            else if (p_tree.IsSapling)
            {
                p_tree.MerchWoodVolCfPa = p_tree.VolTsGrs * p_tree.Tpa;
                p_tree.MerchBarkVolCfPa = p_tree.VolTsGrsBark * p_tree.Tpa;
            }
            else
            {
                p_tree.MerchWoodVolCfPa = p_tree.VolCfNet * p_tree.Tpa;
                p_tree.MerchBarkVolCfPa = p_tree.VolCfNetBark * p_tree.Tpa;
            }

            //merchWoodWtGtPa, merchBarkWtGtPa; Always calculate first because it's used in this equation
            p_tree.MerchWtBdtPa = p_tree.MerchVolCfPa * p_tree.OdWgtWood / 2000;
            p_tree.MerchWoodWtGtPa = p_tree.MerchWoodVolCfPa * p_tree.OdWgtWood / p_tree.DryToGreen / 2000;
            p_tree.MerchBarkWtGtPa = p_tree.MerchBarkVolCfPa * p_tree.OdWgtBark / p_tree.DryToGreen / 2000;
            p_tree.MerchWoodWtBdtPa = p_tree.MerchWoodVolCfPa * p_tree.OdWgtWood / 2000;
            p_tree.MerchBarkWtBdtPa = p_tree.MerchBarkVolCfPa * p_tree.OdWgtBark / 2000;

            //nonMerchVolCfPa
            if (p_tree.IsWoodlandSpecies)
            {
                p_tree.NonMerchVolCfPa = ((p_tree.DryBioAg * ((100 - (double)foundSpecies.WdldBranchesPct) / 100))
                                         * p_tree.Tpa) / p_tree.OdWgtBranch;
            }
            else if (p_tree.IsSapling)
            {
                p_tree.NonMerchVolCfPa = ((p_tree.DryBioAg * ((100 - (double) m_scenarioHarvestMethod.SaplingMerchAsPercentOfTotalVol) / 100)) 
                                         * p_tree.Tpa) / p_tree.OdWgtBranch;
            }
            else
            {
                p_tree.NonMerchVolCfPa = (((p_tree.DryBioStem - p_tree.DryBioStump - p_tree.DryBioBole) * p_tree.Tpa) / p_tree.OdWgtWood) +
                    (((p_tree.DryBioStemBark - p_tree.DryBioStumpBark - p_tree.DryBioBoleBark) * p_tree.Tpa) / p_tree.OdWgtBark) +
                    ((p_tree.DryBioBranch * p_tree.Tpa) / p_tree.OdWgtBranch);

            }

            //nonMerchWtGtPa
            if (p_tree.IsWoodlandSpecies)
            {
                p_tree.NonMerchWtGtPa = ((p_tree.DryBioAg * 
                    ((double)foundSpecies.WdldBranchesPct / 100) * p_tree.Tpa) / p_tree.DryToGreen / 2000);
                p_tree.NonMerchWtBdtPa =((p_tree.DryBioAg *
                    ((double)foundSpecies.WdldBranchesPct / 100) * p_tree.Tpa) / 2000);
            }
            else if (p_tree.IsSapling)
            {
                p_tree.NonMerchWtGtPa = (p_tree.DryBioBranch * p_tree.Tpa)/p_tree.DryToGreen/2000;
                p_tree.NonMerchWtBdtPa = (p_tree.DryBioBranch * p_tree.Tpa) / 2000;
            }
            else
            {
                p_tree.NonMerchWtGtPa = (((p_tree.DryBioStem - p_tree.DryBioStump - p_tree.DryBioBole) * p_tree.Tpa)
                    / p_tree.DryToGreen / 2000) + (((p_tree.DryBioStemBark - p_tree.DryBioStumpBark - p_tree.DryBioBoleBark) * p_tree.Tpa)
                    / p_tree.DryToGreen / 2000) + ((p_tree.DryBioBranch * p_tree.Tpa) / p_tree.DryToGreen / 2000);
                p_tree.NonMerchWtBdtPa = (((p_tree.DryBioStem - p_tree.DryBioStump - p_tree.DryBioBole) * p_tree.Tpa)
                    / 2000) + (((p_tree.DryBioStemBark - p_tree.DryBioStumpBark - p_tree.DryBioBoleBark) * p_tree.Tpa)
                    / 2000) + ((p_tree.DryBioBranch * p_tree.Tpa) / 2000);
            }

            //brushcut
            p_tree.BrushCutVolCfPa = p_tree.MerchWoodVolCfPa + p_tree.MerchBarkVolCfPa + p_tree.NonMerchVolCfPa;
            p_tree.BrushCutWtGtPa = (p_tree.DryBioAg * p_tree.Tpa / p_tree.DryToGreen) / 2000;
            p_tree.BrushCutWtBdtPa = (p_tree.DryBioAg * p_tree.Tpa) / 2000;
        }

        enum OpCostTreeType
        {
            None = 0,
            BC = 1,
            CT = 2,
            SL = 3,
            LL = 4
        };
        
        ///<summary>
        ///Represents a tree in the fvs cutlist
        ///</summary>
        private class tree
        {
            string _strCondId = "";
            string _strPlotId = "";
            string _strRxCycle = "";
            string _strRxPackage = "";
            string _strRx = "";
            string _strRxYear = "";
            double _dblDbh;
            double _dblTpa;
            double _dblVolCfNet;
            double _dblVolCfNetBark;
            double _dblVolCfGrs;
            double _dblVolTsGrs;
            double _dblVolTsGrsBark;
            double _dblDryBioAg;
            double _dblDryBioBole;
            double _dblDryBioBoleBark;
            double _dblDryBioBranch;
            double _dblDryBioStem;
            double _dblDryBioStemBark;
            double _dblDryBioStump;
            double _dblDryBioStumpBark;
            int _intSlope;
            string _strSpcd;
            bool _boolFvsCreatedTree;
            string _strFvsTreeId;
            OpCostTreeType _opCostTreeType;
            int _intSpeciesGroup;
            int _intDiamGroup;
            int _intElev;
            double _dblYardingDistance;
            double _dblOdWgtWood;
            double _dblOdWgtBark;
            double _dblOdWgtBranch;
            double _dblDryToGreen;
            double _dblMerchVolCfPa;
            double _dblMerchWoodVolCfPa;
            double _dblMerchBarkVolCfPa;
            double _dblMerchWtGtPa;
            double _dblMerchWtBdtPa;
            double _dblMerchWoodWtGtPa;
            double _dblMerchWoodWtBdtPa;
            double _dblMerchBarkWtGtPa;
            double _dblMerchBarkWtBdtPa;
            double _dblBrushCutVolCfPa;
            double _dblBrushCutWtGtPa;
            double _dblBrushCutWtBdtPa;
            double _dblNonMerchVolCfPa;
            double _dblNonMerchWtGtPa;
            double _dblNonMerchWtBdtPa;
            bool _blnIsWoodlandSpecies;
            bool _blnIsCull;
            double _dblTravelTime;
            harvestMethod _objHarvestMethod;
            ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem _objDbhDollarValuesItem;

            string _strDebugFile = "";

            public tree()
			{
               
			}

            public string CondId
            {
                get { return _strCondId; }
                set { _strCondId = value; }
            }
            public string PlotId
            {
                get { return _strPlotId; }
                set { _strPlotId = value; }
            }
            public string RxCycle
            {
                get { return _strRxCycle; }
                set { _strRxCycle = value; }
            }
            public string RxPackage
            {
                get { return _strRxPackage; }
                set { _strRxPackage = value; }
            }            
            public string Rx
            {
                get { return _strRx; }
                set { _strRx = value; }
            }            
            public string RxYear
            {
                get { return _strRxYear; }
                set { _strRxYear = value; }
            }
            public double Dbh
            {
                get { return _dblDbh; }
                set { _dblDbh = value; }
            }
            public double Tpa
            {
                get { return _dblTpa; }
                set { _dblTpa = value; }
            }
            public double VolCfNet
            {
                get { return _dblVolCfNet; }
                set { _dblVolCfNet = value; }
            }
            public double VolCfNetBark
            {
                get { return _dblVolCfNetBark; }
                set { _dblVolCfNetBark = value; }
            }
            public double VolCfGrs
            {
                get { return _dblVolCfGrs; }
                set { _dblVolCfGrs = value; }
            }
            public double VolTsGrs
            {
                get { return _dblVolTsGrs; }
                set { _dblVolTsGrs = value; }
            }
            public double VolTsGrsBark
            {
                get { return _dblVolTsGrsBark; }
                set { _dblVolTsGrsBark = value; }
            }
            public double DryBioAg
            {
                get { return _dblDryBioAg; }
                set { _dblDryBioAg = value; }
            }
            public double DryBioBole
            {
                get { return _dblDryBioBole; }
                set { _dblDryBioBole = value; }
            }
            public double DryBioBoleBark
            {
                get { return _dblDryBioBoleBark; }
                set { _dblDryBioBoleBark = value; }
            }
            public double DryBioBranch
            {
                get { return _dblDryBioBranch; }
                set { _dblDryBioBranch = value; }
            }
            public double DryBioStem
            {
                get { return _dblDryBioStem; }
                set { _dblDryBioStem = value; }
            }
            public double DryBioStemBark
            {
                get { return _dblDryBioStemBark; }
                set { _dblDryBioStemBark = value; }
            }
            public double DryBioStump
            {
                get { return _dblDryBioStump; }
                set { _dblDryBioStump = value; }
            }
            public double DryBioStumpBark
            {
                get { return _dblDryBioStumpBark; }
                set { _dblDryBioStumpBark = value; }
            }
            public int Slope
            {
                get { return _intSlope; }
                set { _intSlope = value; }
            }
            public string SpCd
            {
                get { return _strSpcd; }
                set { _strSpcd = value; }
            }
            public bool FvsCreatedTree
            {
                get { return _boolFvsCreatedTree; }
                set { _boolFvsCreatedTree = value; }
            }
            public string FvsTreeId
            {
                get { return _strFvsTreeId; }
                set { _strFvsTreeId = value; }
            }
            public OpCostTreeType TreeType
            {
                get { return _opCostTreeType; }
                set { _opCostTreeType = value; }
            }
            public int SpeciesGroup
            {
                get { return _intSpeciesGroup; }
                set { _intSpeciesGroup = value; }
            }
            public int DiamGroup
            {
                get { return _intDiamGroup; }
                set { _intDiamGroup = value; }
            }
            public int Elevation
            {
                get { return _intElev; }
                set { _intElev = value; }
            }
            public double YardingDistance
            {
                get { return _dblYardingDistance; }
                set { _dblYardingDistance = value; }
            }
            public double OdWgtWood
            {
                get { return _dblOdWgtWood; }
                set { _dblOdWgtWood = value; }
            }
            public double OdWgtBark
            {
                get { return _dblOdWgtBark; }
                set { _dblOdWgtBark = value; }
            }
            public double OdWgtBranch
            {
                get { return _dblOdWgtBranch; }
                set { _dblOdWgtBranch = value; }
            }
            public double DryToGreen
            {
                get { return _dblDryToGreen; }
                set { _dblDryToGreen = value; }
            }
            public double MerchVolCfPa
            {
                get { return _dblMerchVolCfPa; }
                set { _dblMerchVolCfPa = value; }
            }
            public double MerchWoodVolCfPa
            {
                get { return _dblMerchWoodVolCfPa; }
                set { _dblMerchWoodVolCfPa = value; }
            }
            public double MerchBarkVolCfPa
            {
                get { return _dblMerchBarkVolCfPa; }
                set { _dblMerchBarkVolCfPa = value; }
            }
            public double MerchWtGtPa
            {
                get { return _dblMerchWtGtPa; }
                set { _dblMerchWtGtPa = value; }
            }
            public double MerchWtBdtPa
            {
                get { return _dblMerchWtBdtPa; }
                set { _dblMerchWtBdtPa = value; }
            }
            public double MerchWoodWtGtPa
            {
                get { return _dblMerchWoodWtGtPa; }
                set { _dblMerchWoodWtGtPa = value; }
            }
            public double MerchWoodWtBdtPa
            {
                get { return _dblMerchWoodWtBdtPa; }
                set { _dblMerchWoodWtBdtPa = value; }
            }
            public double MerchBarkWtGtPa
            {
                get { return _dblMerchBarkWtGtPa; }
                set { _dblMerchBarkWtGtPa = value; }
            }
            public double MerchBarkWtBdtPa
            {
                get { return _dblMerchBarkWtBdtPa; }
                set { _dblMerchBarkWtBdtPa = value; }
            }
            public double BrushCutVolCfPa
            {
                get { return _dblBrushCutVolCfPa; }
                set { _dblBrushCutVolCfPa = value; }
            }
            public double BrushCutWtGtPa
            {
                get { return _dblBrushCutWtGtPa; }
                set { _dblBrushCutWtGtPa = value; }
            }
            public double BrushCutWtBdtPa
            {
                get { return _dblBrushCutWtBdtPa; }
                set { _dblBrushCutWtBdtPa = value; }
            }
            public double NonMerchVolCfPa
            {
                get { return _dblNonMerchVolCfPa; }
                set { _dblNonMerchVolCfPa = value; }
            }
            public double NonMerchWtGtPa
            {
                get { return _dblNonMerchWtGtPa; }
                set { _dblNonMerchWtGtPa = value; }
            }
            public double NonMerchWtBdtPa
            {
                get { return _dblNonMerchWtBdtPa; }
                set { _dblNonMerchWtBdtPa = value; }
            }
            public harvestMethod HarvestMethod
            {
                get { return _objHarvestMethod; }
                set { _objHarvestMethod = value; }
            }
            public ProcessorScenarioItem.TreeSpeciesAndDbhDollarValuesItem DbhDollarValuesItem
            {
                get { return _objDbhDollarValuesItem; }
                set { _objDbhDollarValuesItem = value; }
            }
            public double TotalVolCfPa
            {
                get 
                {
                    if (_opCostTreeType != OpCostTreeType.BC)
                    {
                        return _dblMerchWoodVolCfPa + _dblMerchBarkVolCfPa + _dblNonMerchVolCfPa;
                    }
                    else
                    {
                        return _dblBrushCutVolCfPa;
                    }
                }
            }
            public double TotalWtGtPa
            {
                get
                {
                    if (_opCostTreeType != OpCostTreeType.BC)
                    {
                        return _dblMerchWoodWtGtPa + _dblMerchBarkWtGtPa + _dblNonMerchWtGtPa;
                    }
                    else
                    {
                        return _dblBrushCutWtGtPa;
                    }
                }
            }
            public double TotalWtBdtPa
            {
                get
                {
                    if (_opCostTreeType != OpCostTreeType.BC)
                    {
                        return _dblMerchWoodWtBdtPa + _dblMerchBarkWtBdtPa + _dblNonMerchWtBdtPa;
                    }
                    else
                    {
                        return _dblBrushCutWtBdtPa;
                    }
                }
            }
            public bool IsWoodlandSpecies
            {
                get { return _blnIsWoodlandSpecies; }
                set { _blnIsWoodlandSpecies = value; }
            }
            public bool IsSapling
            {
                get
                {
                    if (_dblDbh < 5.0)
                    {
                        return true;
                    }
                    else
                    {
                        return false;
                    }
                }
            }
            public bool IsCull
            {
                get { return _blnIsCull; }
                set { _blnIsCull = value; }
            }
            public double TravelTime
            {
                get { return _dblTravelTime; }
                set {_dblTravelTime = value; }
            }

            public int BiosumCategory
            {
                get
                {
                    //if (_objLowestCostHarvestMethod != null)
                    //{
                    //    return _objLowestCostHarvestMethod.BiosumCategory;
                    //}
                    if (_objHarvestMethod != null)
                    {
                        return _objHarvestMethod.BiosumCategory;
                    }
                    else
                    {
                        return -1;
                    }
                }
            }

            public double BaFracCutNumerator
            {
                //tpa * pi * ( dbh/24)^2 
                get { return _dblTpa * Math.PI * Math.Pow((_dblDbh / 24), 2); }
            }

            public double QmdPa
            {
                //tpa * dbh ^ 2
                get { return _dblTpa * Math.Pow(_dblDbh, 2);  }
            }

            public string DebugFile
            {
                set { _strDebugFile = value; }
            }
        }

        private class treeDiamGroup
        {
            int _intDiamGroup;
            double _dblMinDiam;
            double _dblMaxDiam;

            public treeDiamGroup(int diamGroup, double dblMinDiam, double dblMaxDiam)
			{
                _intDiamGroup = diamGroup;
                _dblMinDiam = dblMinDiam;
                _dblMaxDiam = dblMaxDiam;
			}

            public int DiamGroup
            {
                get { return _intDiamGroup; }
            }
            public double MinDiam
            {
                get { return _dblMinDiam; }
            }
            public double MaxDiam
            {
                get { return _dblMaxDiam; }
            }
        }
        private class scenarioHarvestMethod
        {
            double _dblMinSmallLogDbh;
            double _dblMinLargeLogDbh;
            double _dblMinChipDbh;
            int _intSteepSlopePct;
            double _dblMinDbhSteepSlope;
            harvestMethod _objHarvestMethodLowSlope;
            harvestMethod _objHarvestMethodSteepSlope;
            int _intSaplingMerchAsPercentOfTotalVol;
            int _intCullPctThreshold;
            HarvestMethodSelection _objHarvestMethodSelection;

            public scenarioHarvestMethod(double minChipDbh, double minSmallLogDbh, double minLargeLogDbh, int steepSlopePct,
                                         double minDbhSteepSlope,
                                         harvestMethod harvestMethodLowSlope, harvestMethod harvestMethodSteepSlope,
                                         int saplingMerchAsPercentOfTotalVol,
                                         int cullPctThreshold, HarvestMethodSelection harvestMethodSelection)
            {
                _dblMinSmallLogDbh = minSmallLogDbh;
                _dblMinLargeLogDbh = minLargeLogDbh;
                _dblMinChipDbh = minChipDbh;
                _intSteepSlopePct = steepSlopePct;
                _dblMinDbhSteepSlope = minDbhSteepSlope;
                _objHarvestMethodLowSlope = harvestMethodLowSlope;
                _objHarvestMethodSteepSlope = harvestMethodSteepSlope;
                _intSaplingMerchAsPercentOfTotalVol = saplingMerchAsPercentOfTotalVol;
                _intCullPctThreshold = cullPctThreshold;
                _objHarvestMethodSelection = harvestMethodSelection;
            }

            public double MinChipDbh
            {
                get { return _dblMinChipDbh; }
            }
            public double MinSmallLogDbh
            {
                get { return _dblMinSmallLogDbh; }
            }
            public double MinLargeLogDbh
            {
                get { return _dblMinLargeLogDbh; }
            }
            public int SteepSlopePct
            {
                get { return _intSteepSlopePct; }
            }
            public double MinDbhSteepSlope
            {
                get { return _dblMinDbhSteepSlope; }
            }
            public harvestMethod HarvestMethodLowSlope
            {
                get { return _objHarvestMethodLowSlope; }
            }
            public harvestMethod HarvestMethodSteepSlope
            {
                get { return _objHarvestMethodSteepSlope; }
            }
            public int SaplingMerchAsPercentOfTotalVol
            {
                get { return _intSaplingMerchAsPercentOfTotalVol; }
            }
            public int CullPctThreshold
            {
                get { return _intCullPctThreshold; }
            }
            public HarvestMethodSelection HarvMethodSelection
            {
                get { return _objHarvestMethodSelection; }
            }
            // Overriding the ToString method for debugging purposes
            public override string ToString()
            {
                string strScenarioHarvestMethodLowSlope = "";
                string strScenarioHarvestMethodSteepSlope = "";
                if (_objHarvestMethodLowSlope != null)
                    strScenarioHarvestMethodLowSlope = _objHarvestMethodLowSlope.Method;
                if (_objHarvestMethodSteepSlope != null)
                    strScenarioHarvestMethodSteepSlope = _objHarvestMethodSteepSlope.Method;

                return string.Format("MinChipDbh: {0}, MinSmallLogDbh: {1}, MinLargeLogDbh: {2}, SteepSlopePct: {3}, MinDbhSteepSlope: {4}, " +
                    "HarvestMethodLowSlope: {5}, HarvestMethodSteepSlope: {6}, " +
                    "SaplingMerchAsPercentOfTotalVol: {7} CullPctThreshold: {8} " +
                    "HarvestMethodSelection: {9} ]",
                    _dblMinChipDbh, _dblMinSmallLogDbh, _dblMinLargeLogDbh, _intSteepSlopePct, _dblMinDbhSteepSlope,
                    strScenarioHarvestMethodLowSlope, strScenarioHarvestMethodSteepSlope,
                    _intSaplingMerchAsPercentOfTotalVol,  _intCullPctThreshold,
                    _objHarvestMethodSelection.Value);
            }
        }

        private class scenarioMoveInCost
        {
            double _dblYardDistThreshold;
            double _dblAssumedHarvestAreaAc;
            double _dblMoveInTimeMultiplier;
            double _dblMoveInHoursAddend;

            public scenarioMoveInCost(double yardDistThreshold, double assumedHarvestAreaAc, 
                                      double moveInTimeMultiplier, double moveInHoursAddend)
            {
                _dblYardDistThreshold = yardDistThreshold;
                _dblAssumedHarvestAreaAc = assumedHarvestAreaAc;
                _dblMoveInTimeMultiplier = moveInTimeMultiplier;
                _dblMoveInHoursAddend = moveInHoursAddend;
            }

            public double YardDistThreshold
            {
                get { return _dblYardDistThreshold; }
            }
            public double AssumedHarvestAreaAc
            {
                get { return _dblAssumedHarvestAreaAc; }
            }
            public double MoveInTimeMultiplier
            {
                get { return _dblMoveInTimeMultiplier; }
            }
            public double MoveInHoursAddend
            {
                get { return _dblMoveInHoursAddend; }
            }
        }

        private class prescription
        {
            string _strRx = "";
            harvestMethod _objHarvestMethodLowSlope;
            harvestMethod _objHarvestMethodSteepSlope;

            public prescription(string rx, harvestMethod harvestMethodLowSlope, harvestMethod harvestMethodSteepSlope)
            {
                _strRx = rx;
                _objHarvestMethodLowSlope = harvestMethodLowSlope;
                _objHarvestMethodSteepSlope = harvestMethodSteepSlope;
            }

            public string Rx
            {
                get { return _strRx; }
            }
            public harvestMethod HarvestMethodLowSlope
            {
                get { return _objHarvestMethodLowSlope; }
            }
            public harvestMethod HarvestMethodSteepSlope
            {
                get { return _objHarvestMethodSteepSlope; }
            }
        }

        /// <summary>
        /// An opcostInput object represents a line in the opcostInput file
        /// The metrics are aggregated by stand with is a unique concatenation of
        /// conditionId, rxPackage, rx, and rxCycle
        /// </summary>
        private class opcostInput
        {
            string _strCondId = "";
            int _intPercentSlope;
            string _strRxCycle = "";
            string _strRxPackage = "";
            string _strRx = "";
            string _strRxYear = "";
            double _dblYardDist;
            int _intElev;
            harvestMethod _objHarvestMethod;
            scenarioMoveInCost _objScenarioMoveInCost;
            double _dblTotalBcTpa;
            double _dblPerAcBcVolCf;
            double _dblTpaCT;
            double _dblChipMerchVolCfPa;
            double _dblChipWtGtPa;
            double _dblChipMerchWtLbsPa;
            double _dblChipWtLbsPa;
            double _dblTpaSL;
            double _dblSmLogMerchVolCfPa;
            double _dblSmLogWtGtPa;
            double _dblSmLogMerchWtLbsPa;
            double _dblSmLogWtLbsPa;
            double _dblTpaLL;
            double _dblLgLogMerchVolCfPa;
            double _dblLgLogVolCfPa;
            double _dblLgLogWtGtPa;
            double _dblLgLogMerchWtLbsPa;
            double _dblLgLogWtLbsPa;
            double _dblMoveInHours;
            double _dblHarvestArea;
            double _dblUnadjYardDist;
            double _dblUnadjTpaSL;
            double _dblUnadjTpaLL;
            double _dblTotalBaFracCutNumerator;
            double _dblBaFracCut = -1;
            double _dblSmLogQmdPa;
            double _dblLgLogQmdPa;
            double _dblCTQmdPa;
            double _dblSLMeanMerchVol;
            double _dblLLMeanMerchVol;
            double _dblUnadjSLMeanMerchVol;
            double _dblUnadjLLMeanMerchVol;
            double _dblChipFeedWtLbsCT;
            double _dblChipFeedWtLbsSL;
            double _dblChipFeedWtLbsLL;

            public opcostInput(string condId, int percentSlope, string rxCycle, string rxPackage, string rx,
                               string rxYear, double yardingDistance, int elev, harvestMethod harvestMethod, double moveInHours,
                               scenarioMoveInCost scenarioMoveInCost)
            {
                _strCondId = condId;
                _intPercentSlope = percentSlope;
                _strRxCycle = rxCycle;
                _strRxPackage = rxPackage;
                _strRx = rx;
                _strRxYear = rxYear;
                _dblYardDist = yardingDistance;
                _intElev = elev;
                _objHarvestMethod = harvestMethod;
                _dblMoveInHours = moveInHours;
                _dblHarvestArea = scenarioMoveInCost.AssumedHarvestAreaAc;
                _objScenarioMoveInCost = scenarioMoveInCost;

                // Apply move-in costs yarding threshold; Note that this implementation doesn't record the
                // original yarding distance when adjusting to move-in yarding threshold
                if (_dblYardDist < _objScenarioMoveInCost.YardDistThreshold)
                    _dblYardDist = _objScenarioMoveInCost.YardDistThreshold;

                
                //Apply yarding distance minimum
                if (_dblYardDist < _objHarvestMethod.MinYardDistanceFt)
                {
                    _dblUnadjYardDist = _dblYardDist;
                    _dblYardDist = _objHarvestMethod.MinYardDistanceFt;
                }
            }

            public string OpCostStand    
            {
                get { return _strCondId + _strRxPackage + _strRx + _strRxCycle; }
            }
            public int PercentSlope
            {
                get { return _intPercentSlope; }
            }
            public double YardDist
            {
                get { return _dblYardDist; }
            }
            public string RxYear
            {
                get { return _strRxYear; }
            }
            public int ProjectElev
            {
                get { return _intElev; }
            }
            public string RxPackageRxRxCycle
            {
                get { return _strRxPackage + _strRx + _strRxCycle; }
            }
            public harvestMethod HarvestMethod
            {
                get { return _objHarvestMethod; }
            }
            public double TotalBcTpa
            {
                set { _dblTotalBcTpa = value; }
                get { return _dblTotalBcTpa; }
            }
            public double PerAcBcVolCf
            {
                set { _dblPerAcBcVolCf = value; }
                get { return _dblPerAcBcVolCf; }
            }
            public double TpaCT
            {
                set { _dblTpaCT = value; }
                get { return _dblTpaCT; }
            }
            public double ChipMerchVolCfPa
            {
                set { _dblChipMerchVolCfPa = value; }
                get { return _dblChipMerchVolCfPa; }
            }
            public double ChipWtGtPa
            {
                set { _dblChipWtGtPa = value; }
                get { return _dblChipWtGtPa; }
            }
            public double ChipWtLbsPa
            {
                set { _dblChipWtLbsPa = value; }
                get { return _dblChipWtLbsPa; }
            }
            public double ChipMerchWtLbsPa
            {
                set { _dblChipMerchWtLbsPa = value; }
                get { return _dblChipMerchWtLbsPa; }
            }
            public double TpaSL
            {
                set { _dblTpaSL = value; }
                get { return _dblTpaSL; }
            }
            public double SmLogMerchVolCfPa
            {
                set { _dblSmLogMerchVolCfPa = value; }
                get { return _dblSmLogMerchVolCfPa; }
            }

            public double SmLogWtGtPa
            {
                set { _dblSmLogWtGtPa = value; }
                get { return _dblSmLogWtGtPa; }
            }
            public double SmLogMerchWtLbsPa
            {
                set { _dblSmLogMerchWtLbsPa = value; }
                get { return _dblSmLogMerchWtLbsPa; }
            }
            public double SmLogWtLbsPa
            {
                set { _dblSmLogWtLbsPa = value; }
                get { return _dblSmLogWtLbsPa; }
            }

            public double TpaLL
            {
                set { _dblTpaLL = value; }
                get { return _dblTpaLL; }
            }

            public double LgLogMerchVolCfPa
            {
                set { _dblLgLogMerchVolCfPa = value; }
                get { return _dblLgLogMerchVolCfPa; }
            }

            public double LgLogVolCfPa
            {
                set { _dblLgLogVolCfPa = value; }
                get { return _dblLgLogVolCfPa; }
            }
            public double LgLogWtGtPa
            {
                set { _dblLgLogWtGtPa = value; }
                get { return _dblLgLogWtGtPa; }
            }
            public double LgLogMerchWtLbsPa
            {
                set { _dblLgLogMerchWtLbsPa = value; }
                get { return _dblLgLogMerchWtLbsPa; }
            }
            public double LgLogWtLbsPa
            {
                set { _dblLgLogWtLbsPa = value; }
                get { return _dblLgLogWtLbsPa; }
            }
            public string CondId
            {
                set { _strCondId = value; }
                get { return _strCondId; }
            }
            public string RxPackage
            {
                get { return _strRxPackage; }
            }
            public string RxCycle
            {
                get { return _strRxCycle; }
            }
            public string Rx
            {
                get { return _strRx; }
            }
            public double MoveInHours
            {
                get { return _dblMoveInHours; }
            }
            public double HarvestArea
            {
                get { return _dblHarvestArea; }
            }
            public double UnadjYardingDistance
            {
                get { return _dblUnadjYardDist; }
            }
            public double TotalUnadjTpaSL
            {
                set { _dblUnadjTpaSL = value; }
                get { return _dblUnadjTpaSL; }
            }
            public double TotalUnadjTpaLL
            {
                set { _dblUnadjTpaLL = value; }
                get { return _dblUnadjTpaLL; }
            }
            public double TotalBaFracCutNumerator
            {
                set { _dblTotalBaFracCutNumerator = value; }
                get { return _dblTotalBaFracCutNumerator; }
            }
            public double BaFracCut
            {
                set { _dblBaFracCut = value; }
                get { return _dblBaFracCut; }
            }
            public double TotalSmLogQmdPa
            {
                set { _dblSmLogQmdPa = value; }
                get { return _dblSmLogQmdPa; }
            }
            public double TotalLgLogQmdPa
            {
                set { _dblLgLogQmdPa = value; }
                get { return _dblLgLogQmdPa; }
            }
            public double TotalCTQmdPa
            {
                set { _dblCTQmdPa = value; }
                get { return _dblCTQmdPa; }
            }
            public double UnadjSLMeanMerchVol
            {
                set { _dblUnadjSLMeanMerchVol = value; }
                get { return _dblUnadjSLMeanMerchVol; }
            }
            public double UnadjLLMeanMerchVol
            {
                set { _dblUnadjLLMeanMerchVol = value; }
                get { return _dblUnadjLLMeanMerchVol; }
            }
            public double SLMeanMerchVol
            {
                set { _dblSLMeanMerchVol = value; }
                get { return _dblSLMeanMerchVol; }
            }
            public double LLMeanMerchVol
            {
                set { _dblLLMeanMerchVol = value; }
                get { return _dblLLMeanMerchVol; }
            }
            public double ChipFeedWtLbsCT
            {
                set { _dblChipFeedWtLbsCT = value; }
                get { return _dblChipFeedWtLbsCT; }
            }
            public double ChipFeedWtLbsSL
            {
                set { _dblChipFeedWtLbsSL = value; }
                get { return _dblChipFeedWtLbsSL; }
            }
            public double ChipFeedWtLbsLL
            {
                set { _dblChipFeedWtLbsLL = value; }
                get { return _dblChipFeedWtLbsLL; }
            }

            public double QMD_SL
            {
                get 
                {
                    // We may have overwritten the actual tpa value with the adjusted tpa value so we have to
                    // check before using it
                    double dblTotalTpa = _dblTpaSL;
                    if (_dblUnadjTpaSL> 0)
                    {
                        dblTotalTpa = _dblUnadjTpaSL;
                    }
                    if (_dblSmLogQmdPa == 0 || dblTotalTpa == 0)
                    {
                        return 0;
                    }
                    else
                    {
                        return Math.Sqrt(_dblSmLogQmdPa / dblTotalTpa);
                    }
                }
            }
            public double QMD_LL
            {
                get
                {
                    double dblTotalTpa = _dblTpaLL;
                    if (_dblUnadjTpaLL > 0)
                    {
                        dblTotalTpa = _dblUnadjTpaLL;
                    }
                    if (_dblLgLogQmdPa == 0 || dblTotalTpa == 0)
                    {
                        return 0;
                    }
                    else
                    {
                        return Math.Sqrt(_dblLgLogQmdPa / dblTotalTpa);
                    }
                }
            }
            public double QMD_CT
            {
                get
                {
                    if (_dblCTQmdPa == 0 || TpaCT == 0)
                    {
                        return 0;
                    }
                    else
                    {
                        return Math.Sqrt(_dblCTQmdPa / TpaCT);
                    }                   
                }
            }

        }

        /// <summary>
        /// An treeVolValInput object represents a line in the tree vol val file
        /// The metrics are aggregated by conditionId, rxCycle, speciesGroup, and diameterGroup
        /// </summary>
        private class treeVolValInput
        {
            string _strCondId = "";
            string _strRxCycle = "";
            string _strRxPackage = "";
            string _strRx = "";
            int _intSpeciesGroup;
            int _intDiamGroup;
            int _intHarvestMethodCategory;
            double _dblChipMktValPgt;
            double _dblTotalBrushCutVolCfPa;
            double _dblTotalBrushCutWtGtPa;
            double _dblTotalBrushCutWtBdtPa;
            double _dblStandResidueWtGtPa;
            double _dblStandResidueWtBdtPa;
            double _dblChipVolCfPa;
            double _dblChipWtGtPa;
            double _dblChipWtBdtPa;
            double _dblTotalMerchVolCfPa;
            double _dblTotalMerchWoodVolCfPa;
            double _dblTotalMerchBarkVolCfPa;
            double _dblTotalMerchWtGtPa;
            double _dblTotalMerchWoodWtGtPa;
            double _dblTotalMerchBarkWtGtPa;
            double _dblTotalMerchWtBdtPa;
            double _dblTotalMerchWoodWtBdtPa;
            double _dblTotalMerchBarkWtBdtPa;
            double _dblTotalMerchWoodValDpa;
            double _dblTotalWood4WoodVolCfPa;
            double _dblTotalWood4BarkVolCfPa;
            double _dblTotalWood4WoodWtGtPa;
            double _dblTotalWood4BarkWtGtPa;
            double _dblTotalWood4WoodWtBdtPa;
            double _dblTotalWood4BarkWtBdtPa;
            double _dblTotalWood4WoodValDpa;
            double _dblTotalWood5WoodVolCfPa;
            double _dblTotalWood5BarkVolCfPa;
            double _dblTotalWood5WoodWtGtPa;
            double _dblTotalWood5BarkWtGtPa;
            double _dblTotalWood5WoodWtBdtPa;
            double _dblTotalWood5BarkWtBdtPa;
            double _dblTotalWood5WoodValDpa;
            double _dblTotalWood6WoodVolCfPa;
            double _dblTotalWood6BarkVolCfPa;
            double _dblTotalWood6WoodWtGtPa;
            double _dblTotalWood6BarkWtGtPa;
            double _dblTotalWood6WoodWtBdtPa;
            double _dblTotalWood6BarkWtBdtPa;
            double _dblTotalWood6WoodValDpa;

            public treeVolValInput(string condId, string rxCycle, string rxPackage, string rx,
                                    int speciesGroup, int diamGroup,
                                    double chipMktValPgt, int harvestMethodCategory)
            {
                _strCondId = condId;
                _strRxCycle = rxCycle;
                _strRxPackage = rxPackage;
                _strRx = rx;
                _intSpeciesGroup = speciesGroup;
                _intDiamGroup = diamGroup;
                _intHarvestMethodCategory = harvestMethodCategory;
                _dblChipMktValPgt = chipMktValPgt;
            }
            
            public string CondId
            {
                get { return _strCondId; }
            }
            public string Rx
            {
                get { return _strRx; }
            }
            public string RxCycle
            {
                get { return _strRxCycle; }
            }
            public string RxPackage
            {
                get { return _strRxPackage; }
            }
            public int SpeciesGroup
            {
                get { return _intSpeciesGroup; }
                set { _intSpeciesGroup = value; }
            }
            public int DiamGroup
            {
                get { return _intDiamGroup; }
                set { _intDiamGroup = value; }
            }
            public double ChipMktValPgt
            {
                get { return _dblChipMktValPgt; }
            }
            public int HarvestMethodCategory
            {
                get { return _intHarvestMethodCategory; }
            }
            public double TotalBrushCutVolCfPa
            {
                get { return _dblTotalBrushCutVolCfPa; }
                set { _dblTotalBrushCutVolCfPa = value; }
            }
            public double TotalBrushCutWtGtPa
            {
                get { return _dblTotalBrushCutWtGtPa; }
                set { _dblTotalBrushCutWtGtPa = value; }
            }
            public double TotalBrushCutWtBdtPa
            {
                get { return _dblTotalBrushCutWtBdtPa; }
                set { _dblTotalBrushCutWtBdtPa = value; }
            }
            public double StandResidueWtGtPa
            {
                get { return _dblStandResidueWtGtPa; }
                set { _dblStandResidueWtGtPa = value; }
            }
            public double StandResidueWtBdtPa
            {
                get { return _dblStandResidueWtBdtPa; }
                set { _dblStandResidueWtBdtPa = value; }
            }
            public double ChipVolCfPa
            {
                get { return _dblChipVolCfPa; }
                set { _dblChipVolCfPa = value; }
            }
            public double ChipWtGtPa
            {
                get { return _dblChipWtGtPa; }
                set { _dblChipWtGtPa = value; }
            }
            public double ChipWtBdtPa
            {
                get { return _dblChipWtBdtPa; }
                set { _dblChipWtBdtPa = value; }
            }
            public double TotalMerchVolCfPa
            {
                get { return _dblTotalMerchVolCfPa; }
                set { _dblTotalMerchVolCfPa = value; }
            }
            public double TotalMerchWoodVolCfPa
            {
                get { return _dblTotalMerchWoodVolCfPa; }
                set { _dblTotalMerchWoodVolCfPa = value; }
            }
            public double TotalMerchBarkVolCfPa
            {
                get { return _dblTotalMerchBarkVolCfPa; }
                set { _dblTotalMerchBarkVolCfPa = value; }
            }
            public double TotalMerchWtGtPa
            {
                get { return _dblTotalMerchWtGtPa; }
                set { _dblTotalMerchWtGtPa = value; }
            }
            public double TotalMerchWoodWtGtPa
            {
                get { return _dblTotalMerchWoodWtGtPa; }
                set { _dblTotalMerchWoodWtGtPa = value; }
            }
            public double TotalMerchBarkWtGtPa
            {
                get { return _dblTotalMerchBarkWtGtPa; }
                set { _dblTotalMerchBarkWtGtPa = value; }
            }
            public double TotalMerchWtBdtPa
            {
                get { return _dblTotalMerchWtBdtPa; }
                set { _dblTotalMerchWtBdtPa = value; }
            }
            public double TotalMerchWoodWtBdtPa
            {
                get { return _dblTotalMerchWoodWtBdtPa; }
                set { _dblTotalMerchWoodWtBdtPa = value; }
            }
            public double TotalMerchBarkWtBdtPa
            {
                get { return _dblTotalMerchBarkWtBdtPa; }
                set { _dblTotalMerchBarkWtBdtPa = value; }
            }
            public double TotalMerchWoodValDpa
            {
                get { return _dblTotalMerchWoodValDpa; }
                set { _dblTotalMerchWoodValDpa = value; }
            }
            public double TotalWood4WoodVolCfPa
            {
                get { return _dblTotalWood4WoodVolCfPa; }
                set { _dblTotalWood4WoodVolCfPa = value; }
            }
            public double TotalWood4BarkVolCfPa
            {
                get { return _dblTotalWood4BarkVolCfPa; }
                set { _dblTotalWood4BarkVolCfPa = value; }
            }
            public double TotalWood4WoodWtGtPa
            {
                get { return _dblTotalWood4WoodWtGtPa; }
                set { _dblTotalWood4WoodWtGtPa = value; }
            }
            public double TotalWood4BarkWtGtPa
            {
                get { return _dblTotalWood4BarkWtGtPa; }
                set { _dblTotalWood4BarkWtGtPa = value; }
            }
            public double TotalWood4WoodWtBdtPa
            {
                get { return _dblTotalWood4WoodWtBdtPa; }
                set { _dblTotalWood4WoodWtBdtPa = value; }
            }
            public double TotalWood4BarkWtBdtPa
            {
                get { return _dblTotalWood4BarkWtBdtPa; }
                set { _dblTotalWood4BarkWtBdtPa = value; }
            }
            public double TotalWood4WoodValDpa
            {
                get { return _dblTotalWood4WoodValDpa; }
                set { _dblTotalWood4WoodValDpa = value; }
            }
            public double TotalWood5WoodVolCfPa
            {
                get { return _dblTotalWood5WoodVolCfPa; }
                set { _dblTotalWood5WoodVolCfPa = value; }
            }
            public double TotalWood5BarkVolCfPa
            {
                get { return _dblTotalWood5BarkVolCfPa; }
                set { _dblTotalWood5BarkVolCfPa = value; }
            }
            public double TotalWood5WoodWtGtPa
            {
                get { return _dblTotalWood5WoodWtGtPa; }
                set { _dblTotalWood5WoodWtGtPa = value; }
            }
            public double TotalWood5BarkWtGtPa
            {
                get { return _dblTotalWood5BarkWtGtPa; }
                set { _dblTotalWood5BarkWtGtPa = value; }
            }
            public double TotalWood5WoodWtBdtPa
            {
                get { return _dblTotalWood5WoodWtBdtPa; }
                set { _dblTotalWood5WoodWtBdtPa = value; }
            }
            public double TotalWood5BarkWtBdtPa
            {
                get { return _dblTotalWood5BarkWtBdtPa; }
                set { _dblTotalWood5BarkWtBdtPa = value; }
            }
            public double TotalWood5WoodValDpa
            {
                get { return _dblTotalWood5WoodValDpa; }
                set { _dblTotalWood5WoodValDpa = value; }
            }
            public double TotalWood6WoodVolCfPa
            {
                get { return _dblTotalWood6WoodVolCfPa; }
                set { _dblTotalWood6WoodVolCfPa = value; }
            }
            public double TotalWood6BarkVolCfPa
            {
                get { return _dblTotalWood6BarkVolCfPa; }
                set { _dblTotalWood6BarkVolCfPa = value; }
            }
            public double TotalWood6WoodWtGtPa
            {
                get { return _dblTotalWood6WoodWtGtPa; }
                set { _dblTotalWood6WoodWtGtPa = value; }
            }
            public double TotalWood6BarkWtGtPa
            {
                get { return _dblTotalWood6BarkWtGtPa; }
                set { _dblTotalWood6BarkWtGtPa = value; }
            }
            public double TotalWood6WoodWtBdtPa
            {
                get { return _dblTotalWood6WoodWtBdtPa; }
                set { _dblTotalWood6WoodWtBdtPa = value; }
            }
            public double TotalWood6BarkWtBdtPa
            {
                get { return _dblTotalWood6BarkWtBdtPa; }
                set { _dblTotalWood6BarkWtBdtPa = value; }
            }
            public double TotalWood6WoodValDpa
            {
                get { return _dblTotalWood6WoodValDpa; }
                set { _dblTotalWood6WoodValDpa = value; }
            }

        }

        private class treeSpecies
        {
            string _strSpcd = "";
            int _intSpeciesGroup;
            double _dblDryToGreen;
            bool _blnIsWoodlandSpecies;
            int _intWdldMerchWoodPct;
            int _intWdldMerchBarkPct;
            int _intWdldBranchesPct;

            public treeSpecies(string spCd, int speciesGroup, double dryToGreen, bool isWoodlandSpecies,
                int wdldMerchWoodPct, int wdldMerchBarkPct, int wdldBranchesPct)
            {
                _strSpcd = spCd;
                _intSpeciesGroup = speciesGroup;
                _dblDryToGreen = dryToGreen;
                _blnIsWoodlandSpecies = isWoodlandSpecies;
                _intWdldMerchWoodPct = wdldMerchWoodPct;
                _intWdldMerchBarkPct = wdldMerchBarkPct;
                _intWdldBranchesPct = wdldBranchesPct;
            }

            public string Spcd
            {
                get { return _strSpcd; }
            }
            public int SpeciesGroup
            {
                get { return _intSpeciesGroup; }
            }
            public double DryToGreen
            {
                get { return _dblDryToGreen; }
            }
            public bool IsWoodlandSpecies
            {
                get { return _blnIsWoodlandSpecies; }
            }
            public int WdldMerchWoodPct
            {
                get { return _intWdldMerchWoodPct; }
            }
            public int WdldMerchBarkPct
            {
                get { return _intWdldMerchBarkPct; }
            }
            public int WdldBranchesPct
            {
                get { return _intWdldBranchesPct; }
            }
        }

        public class Escalators
        {
            double _dblEnergyWoodRevCycle2;
            double _dblEnergyWoodRevCycle3;
            double _dblEnergyWoodRevCycle4;
            double _dblMerchWoodRevCycle2;
            double _dblMerchWoodRevCycle3;
            double _dblMerchWoodRevCycle4;
            double _dblOperatingCostsCycle2;
            double _dblOperatingCostsCycle3;
            double _dblOperatingCostsCycle4;



            public Escalators(double energyWoodRevCycle2, double energyWoodRevCycle3, double energyWoodRevCycle4,
                              double merchWoodRevCycle2, double merchWoodRevCycle3, double merchWoodRevCycle4,
                              double operatingCostsCycle2, double operatingCostsCycle3, double operatingCostsCycle4)
            {
                _dblEnergyWoodRevCycle2 = energyWoodRevCycle2;
                _dblEnergyWoodRevCycle3 = energyWoodRevCycle3;
                _dblEnergyWoodRevCycle4 = energyWoodRevCycle4;
                _dblMerchWoodRevCycle2 = merchWoodRevCycle2;
                _dblMerchWoodRevCycle3 = merchWoodRevCycle3;
                _dblMerchWoodRevCycle4 = merchWoodRevCycle4;
                _dblOperatingCostsCycle2 = operatingCostsCycle2;
                _dblOperatingCostsCycle3 = operatingCostsCycle3;
                _dblOperatingCostsCycle4 = operatingCostsCycle4;
            }

            public double EnergyWoodRevCycle2
            {
                get { return _dblEnergyWoodRevCycle2; }
            }
            public double EnergyWoodRevCycle3
            {
                get { return _dblEnergyWoodRevCycle3; }
            }
            public double EnergyWoodRevCycle4
            {
                get { return _dblEnergyWoodRevCycle4; }
            }
            public double MerchWoodRevCycle2
            {
                get { return _dblMerchWoodRevCycle2; }
            }
            public double MerchWoodRevCycle3
            {
                get { return _dblMerchWoodRevCycle3; }
            }
            public double MerchWoodRevCycle4
            {
                get { return _dblMerchWoodRevCycle4; }
            }
            public double OperatingCostsCycle2
            {
                get { return _dblOperatingCostsCycle2; }
            }
            public double OperatingCostsCycle3
            {
                get { return _dblOperatingCostsCycle3; }
            }
            public double OperatingCostsCycle4
            {
                get { return _dblOperatingCostsCycle4; }
            }
        }

        private class harvestMethod
        {
            bool _blnSteepSlope;
            string _strMethod;
            int _intBiosumCategory;
            double _dblMinTpa;
            double _dblMinYardDistanceFt;
            double _dblMinAvgTreeVolCf;

            public harvestMethod(bool steepSlope, string method, int biosumCategory, double minTpa, double minYardDistanceFt,
                                 double minAvgTreeVolCf)
            {
                _blnSteepSlope = steepSlope;
                _strMethod = method;
                _intBiosumCategory = biosumCategory;
                _dblMinTpa = minTpa;
                _dblMinYardDistanceFt = minYardDistanceFt;
                _dblMinAvgTreeVolCf = minAvgTreeVolCf;
            }

            public bool SteepSlope
            {
                get { return _blnSteepSlope; }
            }
            public string Method
            {
                get { return _strMethod; }
            }
            public int BiosumCategory
            {
                get { return _intBiosumCategory; }
            }
            public double MinTpa
            {
                get { return _dblMinTpa; }
            }
            public double MinYardDistanceFt
            {
                get { return _dblMinYardDistanceFt; }
            }
            public double MinAvgTreeVolCf
            {
                get { return _dblMinAvgTreeVolCf; }
            }
        }
        private System.Collections.Generic.IDictionary<String, double> LoadTravelTimes(string p_strTravelTimesDbPath, string p_strTravelTimesTable)
        {
            System.Collections.Generic.IDictionary<String, double> dictTravelTimes =
                new System.Collections.Generic.Dictionary<String, double>();
            string strConn = SQLite.GetConnectionString(p_strTravelTimesDbPath);
            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(strConn))
            {
                conn.Open();
                string strSQL = "SELECT MIN(ONE_WAY_HOURS) AS min_one_way_hours, BIOSUM_PLOT_ID " +
                                "FROM " + p_strTravelTimesTable +
                                " WHERE ONE_WAY_HOURS > 0 " +
                                "GROUP BY BIOSUM_PLOT_ID";
                SQLite.SqlQueryReader(conn, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    while (SQLite.m_DataReader.Read())
                    {
                        string strPlotId = Convert.ToString(SQLite.m_DataReader["biosum_plot_id"]).Trim();
                        double dblTravelTime = Convert.ToDouble(SQLite.m_DataReader["min_one_way_hours"]);
                        dictTravelTimes.Add(strPlotId, dblTravelTime);
                    }
                }
                SQLite.m_DataReader.Close();
            }
            return dictTravelTimes;
        }

        private System.Collections.Generic.IDictionary<String, double> LoadFvsPreBasalArea(string p_strVariant, string p_strRxPackage)
        {
            System.Collections.Generic.IDictionary<String, double> dictPreBasalArea =
                new System.Collections.Generic.Dictionary<String, double>();
            string strConn = SQLite.GetConnectionString($@"{frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim()}\{Tables.FVS.DefaultFVSOutPrePostDbFile}");
            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(strConn))
            {
                conn.Open();
                string strSQL = "SELECT TRIM(biosum_cond_id) || TRIM(rxpackage) || TRIM(rx) || TRIM(rxcycle) as OpCostStandId, BA" +
                                " FROM " + Tables.FVS.DefaultPreFVSSummaryTableName +
                                " WHERE fvs_variant = '" + p_strVariant + "' and rxpackage = '" + p_strRxPackage + "'"; 
                SQLite.SqlQueryReader(conn, strSQL);
                if (SQLite.m_DataReader.HasRows)
                {
                    while (SQLite.m_DataReader.Read())
                    {
                        string strOpCostStandId = Convert.ToString(SQLite.m_DataReader["OpCostStandId"]).Trim();
                        double dblBasalArea = Convert.ToDouble(SQLite.m_DataReader["BA"]);
                        dictPreBasalArea.Add(strOpCostStandId, dblBasalArea);
                    }
                }
                SQLite.m_DataReader.Close();
            }
            return dictPreBasalArea;
        }

    }
}
