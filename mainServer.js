const xlsx = require('xlsx');
const odbc = require('odbc');
const fs = require('fs');
const path = require('path');

// Function to read values from column A of an Excel spreadsheet
function readExcelColumnA(filePath) {
    const workbook = xlsx.readFile(filePath);
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const columnAValues = [];

    for (let cell in sheet) {
        if (cell.startsWith('A') && cell !== 'A1') { // Skip header
            columnAValues.push(String(sheet[cell].v)); // Ensure all values are strings from Excel
        }
    }

    return columnAValues;
}

// Function to format values for SQL IN statement
function formatValues(values) {
    return values
        .map(value => `'${value}'`)
        .join(', ');
}

function removeMatchingValues(formattedValues, actualCostItems) {
    // Extract INV_ITEM_ID values from actualCostItems
    const invItemIds = actualCostItems.flat().map(item => String(item.INV_ITEM_ID));

    // Filter formattedValues to remove matching INV_ITEM_IDs, ensuring each value is a string for comparison
    const filteredValues = formattedValues.filter(value => !invItemIds.includes(String(value)));

    return filteredValues;
}

// Function to export data to an Excel file with multiple sheets
function exportToExcel(data, fileName) {
    const workbook = xlsx.utils.book_new();

    if (data.jobsInFlight && data.jobsInFlight.length > 0) {
        const jobsSheet = xlsx.utils.json_to_sheet(data.jobsInFlight);
        xlsx.utils.book_append_sheet(workbook, jobsSheet, 'Jobs In Flight');
    }
    if (data.physicalInventory && data.physicalInventory.length > 0) {
        const inventorySheet = xlsx.utils.json_to_sheet(data.physicalInventory);
        xlsx.utils.book_append_sheet(workbook, inventorySheet, 'Physical Inventory');
    }
    if (data.allocated && data.allocated.length > 0) {
        const allocSheet = xlsx.utils.json_to_sheet(data.allocated);
        xlsx.utils.book_append_sheet(workbook, allocSheet, 'Inventory Allocated');
    }
    if (data.components && data.components.length > 0) {
        const compSheet = xlsx.utils.json_to_sheet(data.components);
        xlsx.utils.book_append_sheet(workbook, compSheet, 'Component Quantity');
    }

    xlsx.writeFile(workbook, fileName);
}
// Function to connect to Oracle DB and execute query
async function queryOracleDB(values) { // Keep this function as is, but it will be called by processItemIds
    console.log('Connecting to Oracle 9.1...');
    // IMPORTANT: Replace placeholders with your actual connection details
    const connection = await odbc.connect(`DSN=YOUR_DSN_91;DBQ=YOUR_DB_91;DBA=W;APA=T;EXC=F;FEN=T;QTO=T;FRC=10;FDL=10;LOB=T;RST
            =T;BTD=F;BNF=F;BAM=IfAllSuccessful;NUM=NLS;DPM=F;MTS=T;MDI=F;CSR=F;FWC=F;FBS=640
            00;TLO=O;MLD=0;ODA=F`);
    console.log('Connected to Oracle 9.1');
    const formattedValues = values;

    const costMethodQuery = `SELECT INV_ITEM_ID, CM_PROFILE_ID FROM YOUR_SCHEMA.PS_CM_ITEM_METHOD WHERE BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT' AND INV_ITEM_ID IN (${formattedValues})`;
    const lotControlCountQuery = `SELECT COUNT(*) AS COUNT FROM YOUR_SCHEMA.PS_lot_control_inv inv WHERE inv.inv_item_id IN (${formattedValues}) AND QTY_ONHAND > 0 AND inv.CONFIG_LOT_ASSIGN = 'N';`;
    const prodCostHeaderInsertCountQuery = `SELECT count(*) as count FROM
    (SELECT DISTINCT PRD.BUSINESS_UNIT, PRD.INV_ITEM_ID, AA.INV_LOT_ID AS CONFIG_CODE, PRD.EFFDT
    FROM YOUR_SCHEMA.PS_CM_PRODCOSTH PRD,
    (SELECT * FROM
    (SELECT DISTINCT 'YOUR_BUSINESS_UNIT' AS BUSINESS_UNIT, INV_ITEM_ID,INV_LOT_ID
    FROM YOUR_SCHEMA.PS_PHYSICAL_INV WHERE INV_ITEM_ID IN (${formattedValues})
    AND QTY_BASE>0) A 
    WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE FROM YOUR_SCHEMA.PS_CM_PRODCOSTH B WHERE INV_ITEM_ID IN (${formattedValues})
    AND A.BUSINESS_UNIT = B.BUSINESS_UNIT
    AND A.INV_ITEM_ID = B.INV_ITEM_ID
    AND A.INV_LOT_ID = B.CONFIG_CODE)) AA 
    WHERE PRD.BUSINESS_UNIT = AA.BUSINESS_UNIT
    AND PRD.INV_ITEM_ID = AA.INV_ITEM_ID
    AND PRD.CONFIG_CODE = ' '
    AND PRD.EFFDT = (SELECT MAX(EFFDT) FROM
    YOUR_SCHEMA.PS_CM_PRODCOSTH B
    WHERE B.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
    AND AA.INV_ITEM_ID = B.INV_ITEM_ID)) A 

    WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE, B.EFFDT FROM YOUR_SCHEMA.PS_CM_PRODCOSTH B WHERE INV_ITEM_ID IN (${formattedValues}) 
    AND A.BUSINESS_UNIT = B.BUSINESS_UNIT
    AND A.INV_ITEM_ID = B.INV_ITEM_ID
    AND A.EFFDT = B.EFFDT
    AND A.CONFIG_CODE = B.CONFIG_CODE);`;
    const prodCostInsertCountQuery = `SELECT count(*) as COUNT FROM
    (SELECT DISTINCT PRD.BUSINESS_UNIT, PRD.INV_ITEM_ID, AA.INV_LOT_ID AS CONFIG_CODE, PRD.EFFDT,PRD.COST_ELEMENT, PRD.TL_COST, PRD.LL_COST, PRD.TRANSACTION_GROUP
    FROM YOUR_SCHEMA.PS_CM_PRODCOST PRD,
    (SELECT * FROM
    (SELECT DISTINCT 'YOUR_BUSINESS_UNIT' AS BUSINESS_UNIT, INV_ITEM_ID,INV_LOT_ID
    FROM YOUR_SCHEMA.PS_PHYSICAL_INV WHERE INV_ITEM_ID IN (${formattedValues})
    AND QTY_BASE>0) Z --TO GET WHERE PARTS ARE IN STOCK
    WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE FROM YOUR_SCHEMA.PS_CM_PRODCOST B WHERE INV_ITEM_ID IN (${formattedValues})
    AND Z.BUSINESS_UNIT = B.BUSINESS_UNIT
    AND Z.INV_ITEM_ID = B.INV_ITEM_ID
    AND Z.INV_LOT_ID = B.CONFIG_CODE)) AA --TO GET WHERE THEY AREN'T CREATED AT MSTRX
    WHERE PRD.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
    AND PRD.BUSINESS_UNIT = AA.BUSINESS_UNIT
    AND PRD.INV_ITEM_ID = AA.INV_ITEM_ID
    AND PRD.EFFDT = (SELECT MAX(EFFDT) FROM
    YOUR_SCHEMA.PS_CM_PRODCOST B
    WHERE B.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
    AND AA.INV_ITEM_ID = B.INV_ITEM_ID
    AND PRD.CONFIG_CODE = ' '
    )) A

    WHERE NOT EXISTS (SELECT 'YOUR_BUSINESS_UNIT', B.INV_ITEM_ID, B.CONFIG_CODE, B.EFFDT, B.COST_ELEMENT FROM YOUR_SCHEMA.PS_CM_PRODCOST B WHERE INV_ITEM_ID IN (${formattedValues})
    AND A.BUSINESS_UNIT = B.BUSINESS_UNIT
    AND A.INV_ITEM_ID = B.INV_ITEM_ID
    AND A.EFFDT = B.EFFDT
    AND A.CONFIG_CODE = B.CONFIG_CODE
    AND A.COST_ELEMENT = B.COST_ELEMENT);`;
    const copyProdCostInsertCountQuery = `SELECT COUNT(*) as COUNT FROM (SELECT BASE.BUSINESS_UNIT, BASE.INV_ITEM_ID, PARTS.NEW_LOT AS CONFIG_CODE, BASE.EFFDT, BASE.COST_ELEMENT, BASE.TL_COST, BASE.LL_COST, BASE.TRANSACTION_GROUP
    FROM YOUR_SCHEMA.PS_CM_PRODCOST BASE,

    (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT
        FROM YOUR_SCHEMA.PS_PHYSICAL_INV A,
        YOUR_SCHEMA.PS_MASTER_ITEM_TBL B
        WHERE A.QTY_BASE >0
        AND A.INV_ITEM_ID IN (${formattedValues})
        AND A.INV_ITEM_ID = B.INV_ITEM_ID
        AND B.SETID = 'YOUR_SET_ID'
        AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM YOUR_SCHEMA.PS_CM_PRODCOSTH Z
        WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT
        AND A.INV_ITEM_ID = Z.INV_ITEM_ID
        AND A.INV_LOT_ID = Z.CONFIG_CODE)
        AND A.BUSINESS_UNIT NOT IN (SELECT BUSINESS_UNIT FROM YOUR_SCHEMA.PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS

        WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
        AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID
        AND BASE.CONFIG_CODE = ' '
        AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM
        YOUR_SCHEMA.PS_CM_PRODCOST BB
        WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
        AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID
        AND BB.CONFIG_CODE = ' '));`;
    const copyProdCostHeaderInsertCountQuery = `SELECT COUNT(*) as COUNT FROM (SELECT DISTINCT BASE.BUSINESS_UNIT, BASE.INV_ITEM_ID, PARTS.NEW_LOT AS CONFIG_CODE, BASE.EFFDT
    FROM YOUR_SCHEMA.PS_CM_PRODCOST BASE,

    (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT
    FROM YOUR_SCHEMA.PS_PHYSICAL_INV A,
    YOUR_SCHEMA.PS_MASTER_ITEM_TBL B
    WHERE A.QTY_BASE >0
    AND A.INV_ITEM_ID IN (${formattedValues})
    AND A.INV_ITEM_ID = B.INV_ITEM_ID
    AND B.SETID = 'YOUR_SET_ID'
    AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM YOUR_SCHEMA.PS_CM_PRODCOSTH Z
    WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT
    AND A.INV_ITEM_ID = Z.INV_ITEM_ID
    AND A.INV_LOT_ID = Z.CONFIG_CODE)
    AND A.BUSINESS_UNIT NOT IN (SELECT BUSINESS_UNIT FROM YOUR_SCHEMA.PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS

    WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
    AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID
    AND BASE.CONFIG_CODE = ' '
    AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM
    YOUR_SCHEMA.PS_CM_PRODCOST BB
    WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
    AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID
    AND BB.CONFIG_CODE = ' '));`;
    const masterItemUpdateCountQuery = `SELECT COUNT(*) AS COUNT FROM YOUR_SCHEMA.PS_MASTER_ITEM_TBL WHERE INV_ITEM_ID IN (${formattedValues}) AND (LOT_CONTROL = 'N' OR CFG_CODE_OPT = 'N' OR CFG_COST_OPT = 'N');`;

    try {
        console.log('Executing 9.1 Queries...');
        const costMethodResults = await connection.query(costMethodQuery);
        const lotControlCountResults = await connection.query(lotControlCountQuery);
        const prodCostHeaderInsertCountResults = await connection.query(prodCostHeaderInsertCountQuery);
        const prodCostInsertCountResults = await connection.query(prodCostInsertCountQuery);
        const copyProdCostInsertCountResults = await connection.query(copyProdCostInsertCountQuery);
        const copyProdCostHeaderInsertCountResults = await connection.query(copyProdCostHeaderInsertCountQuery);
        const masterItemUpdateCountResults = await connection.query(masterItemUpdateCountQuery);
        console.log('9.1 queries complete.');

        return [costMethodResults, lotControlCountResults, prodCostHeaderInsertCountResults, prodCostInsertCountResults, copyProdCostInsertCountResults, copyProdCostHeaderInsertCountResults, masterItemUpdateCountResults];
    } catch (error) {
        console.error('Error executing query:', error);
        throw error;
    } finally {
        await connection.close();
        console.log('Connection closed');
    }
}

async function queryOracleDBCheck(values) { // Keep this function as is
    console.log('Connecting to Oracle to check Jobs/Allocations...');
    // IMPORTANT: Replace placeholders with your actual connection details
    const connection = await odbc.connect(`DSN=YOUR_DSN_75;UID=YOUR_USERNAME;PWD=YOUR_PASSWORD;DBQ=YOUR_DB_75;DBA=W;APA=T;EXC=F;FEN=T;QTO=T;
        FRC=10;FDL=10;LOB=T;RST=T;BTD=F;BNF=F;BAM=IfAllSuccessful;NUM=NLS;DPM=F;MTS=T;MDI=F;CSR=F;FWC=F;FBS=64000;TLO=O;MLD=0;ODA=F;`);
    console.log('Connected to Oracle');

    const formattedValues = formatValues(values);

    const componentUsageQuery = `SELECT * FROM YOUR_SCHEMA.PS_SF_COMP_LIST WHERE PRODUCTION_ID IN (SELECT PRODUCTION_ID FROM PS_SF_PRDNID_HEADR WHERE COMPONENT_ID IN (${formattedValues}) AND PROD_STATUS IN ('10', '20', '30')) AND ISSUE_QTY > '0';`;
    const allocatedQuantityQuery = `SELECT * FROM YOUR_SCHEMA.PS_FAS_Q_LN_ALLOC WHERE INV_ITEM_ID IN (${formattedValues}) AND FAS_QTY_ALLOC > 0;`;
    const physicalInventoryQuery = `SELECT * FROM PS_PHYSICAL_INV INV, PS_MASTER_ITEM_TBL MSTR
        WHERE INV.INV_ITEM_ID IN (${formattedValues}) 
        AND INV.QTY_BASE >0
        AND INV.INV_ITEM_ID = MSTR.INV_ITEM_ID
        AND MSTR.LOT_CONTROL = 'N'
        AND BUSINESS_UNIT IN (SELECT BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN 
        WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1');`;
    const jobsInFlightQuery = `SELECT DISTINCT(INV_ITEM_ID) FROM PS_SF_PRDNID_HEADR WHERE INV_ITEM_ID IN (${formattedValues}) AND PROD_STATUS IN ('10', '20', '30')`;

    try {
        console.log('Executing exclusion checks...');
        const componentUsageResults = await connection.query(componentUsageQuery);
        const allocatedQuantityResults = await connection.query(allocatedQuantityQuery);
        const physicalInventoryResults = await connection.query(physicalInventoryQuery);
        const jobsInFlightResults = await connection.query(jobsInFlightQuery);
        console.log('Exclusion checks complete.');

        return [componentUsageResults, allocatedQuantityResults, physicalInventoryResults, jobsInFlightResults];
    } catch (error) {
        console.error('Error executing exclusion check queries:', error);
        throw error; // Re-throw the error to be caught by the caller
    } finally {
        await connection.close();
        console.log('Connection closed');
    }
}

async function queryOracleDB1(values) { // Keep this function as is
    console.log('Connecting to Oracle 7.53...');
    // IMPORTANT: Replace placeholders with your actual connection details
    const connection1 = await odbc.connect(`DSN=YOUR_DSN_75;UID=YOUR_USERNAME;PWD=YOUR_PASSWORD;DBQ=YOUR_DB_75;DBA=W;APA=T;EXC=F;FEN=T;QTO=T;
        FRC=10;FDL=10;LOB=T;RST=T;BTD=F;BNF=F;BAM=IfAllSuccessful;NUM=NLS;DPM=F;MTS=T;MDI=F;CSR=F;FWC=F;FBS=64000;TLO=O;MLD=0;ODA=F;`);
    console.log('Connected to Oracle 7.53');
    const formattedValues1 = values;

    const invCostTypeQuery = `SELECT INV_ITEM_ID, INV_COST_TYPE FROM YOUR_SCHEMA.PS_INV_ITEMS WHERE INV_ITEM_ID IN (${formattedValues1})`;

    const buItemsInsertCountQuery = `SELECT count(*) as Count FROM
        (SELECT /*+ USE_NL (a,b)*/
        C.BUSINESS_UNIT,
        A.INV_ITEM_ID,
        '' AS LAST_ADJUSTMENT,
        A.LAST_ORDER,
        '' AS LAST_ORDER_DATE,
        '' AS LAST_PUTAWAY_DATE,
        0 AS QTY_AVAILABLE,
        0 AS QTY_RESERVED,
        0 AS QTY_OWNED,
        0 AS QTY_ONHAND,
        ' ' AS LAST_DEMAND_CALC,
        A.LAST_MO_DEMAND,
        A.LAST_QTR_DEMAND,
        A.LAST_2QTR_DEMAND,
        A.LAST_ANNUAL_DEMAND,
        A.LAST_UD_DEMAND,
        '' AS LAST_DEMAND_DATE,
        A.REPLENISH_CLASS,
        A.REPL_CALC_PERIOD,
        A.REPLENISH_LEAD,
        A.HISTORICAL_LEAD,
        A.PROJECTED_LEAD,
        A.SAFETY_STOCK,
        A.STOCKOUT_RATE,
        0 AS REORDER_POINT,
        0 AS REORDER_QTY,
        A.QTY_IUT_PAR,
        A.EOQ,
        A.AOQ,
        A.FOQ,
        0 AS QTY_MAXIMUM,
        A.DAYS_SUPPLY,
        A.ORDER_MULTIPLE,
        A.SAFETY_LEAD_TIME,
        A.TARGET_LEVEL,
        A.EXCESS_BU,
        A.LAST_ISS_EXCESS,
        A.PLANNED_LOSS,
        A.USE_UP_QOH,
        A.INSPECT_TIME,
        A.DOCK_TO_STOCK,
        A.COST_ELEMENT,
        A.COST_GROUP_CD,
        SYSDATE AS LAST_CYCLE_COUNT,
        '' AS LAST_PIT_COUNT,
        '' AS LAST_UTIL_REVIEW,
        '' AS NEXT_UTIL_REVIEW,
        A.RELATED_ITEM_ID,
        A.ROPC_INSTANCE,
        A.ROPC_STATUS,
        A.SSTC_INSTANCE,
        A.SSTC_STATUS,
        A.EOQC_INSTANCE,
        A.EOQC_STATUS,
        A.HLDC_INSTANCE,
        A.HLDC_STATUS,
        A.ANNDM_INSTANCE,
        A.ANNDM_STATUS,
        A.CYCLE_INSTANCE,
        'Y' AS NO_REPLENISH_FLG,
        A.INCL_WIP_QTY_FLG,
        A.SOURCE_CODE,
        'N' AS PHANTOM_ITEM_FLAG,
        A.BOM_USAGE,
        SYSDATE AS DT_TIMESTAMP,
        A.LAST_PRICE_PAID,
        A.AVERAGE_COST,
        A.CURRENT_COST,
        A.DFLT_ACTUAL_COST,
        A.EXCESS_INVENTORY,
        A.REVISION_CONTROL,
        A.ISSUE_METHOD,
        A.STAGED_DATE_FLAG,
        A.ISSUE_MULTIPLE,
        A.REPLENISH_POINT,
        A.WIP_MIN_QTY,
        A.PLANNER_CD,
        A.YIELD_CALC_FLG,
        A.PRDN_AREA_CODE,
        A.TRANSIT_COST_TYP,
        A.UOM_CONV_FLAG,
        A.MASTER_RTG_OPT,
        A.REF_ROUTING_ITEM,
        A.STD_PACK_UOM,
        A.FORECAST_ITEM_FLAG,
        A.COUNTRY_IST_ORIGIN,
        A.IST_REGION_ORIGIN
        FROM
        YOUR_SCHEMA.PS_BU_ITEMS_INV A,
        YOUR_SCHEMA.PS_INV_ITEMS B,
        (SELECT X.BUSINESS_UNIT AS BUSINESS_UNIT FROM YOUR_SCHEMA.PS_BUS_UNIT_TBL_IN X WHERE X.IBU_GROUP = 'YOUR_IBU_GROUP' AND X.BU_STATUS = '1') C
        WHERE A.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
        AND b.SETID = 'YOUR_SET_ID'
        AND A.INV_ITEM_ID = B.INV_ITEM_ID
        AND B.EFFDT =
        (SELECT MAX (B_ED.EFFDT)
        FROM PS_INV_ITEMS B_ED
        WHERE B.SETID = B_ED.SETID
        AND B.INV_ITEM_ID = B_ED.INV_ITEM_ID
        AND B_ED.EFFDT <= SYSDATE)
        AND A.INV_ITEM_ID IN (${formattedValues1})) ab

        WHERE NOT EXISTS (SELECT INV.INV_ITEM_ID, INV.BUSINESS_UNIT FROM YOUR_SCHEMA.PS_BU_ITEMS_INV INV WHERE INV.INV_ITEM_ID IN
        (${formattedValues1})
        AND (INV.BUSINESS_UNIT IN (SELECT Z.BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN Z WHERE Z.IBU_GROUP = 'YOUR_IBU_GROUP'
        AND Z.BU_STATUS = '1'))
        AND INV.BUSINESS_UNIT = AB.BUSINESS_UNIT
        AND INV.INV_ITEM_ID = AB.INV_ITEM_ID);`;
    const defaultLocationInsertCountQuery = `SELECT
        count(*) as Count
        FROM
        YOUR_SCHEMA.PS_DEFAULT_LOC_INV DL,
        YOUR_SCHEMA.PS_BUS_UNIT_TBL_IN VW
        WHERE NOT EXISTS (
        SELECT BUSINESS_UNIT, INV_ITEM_ID, DEF_LOC_TYPE FROM YOUR_SCHEMA.PS_DEFAULT_LOC_INV DL2
        WHERE
        DL2.BUSINESS_UNIT = VW.BUSINESS_UNIT
        AND DL.INV_ITEM_ID = DL2.INV_ITEM_ID)
        AND DL.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
        AND VW.IBU_GROUP = 'YOUR_IBU_GROUP'
        AND VW.BU_STATUS = '1'
        AND DL.INV_ITEM_ID IN (${formattedValues1});`;
    const prodCostHeaderInsertCountQuery = `SELECT count(*) as count FROM
        (SELECT DISTINCT PRD.BUSINESS_UNIT, PRD.INV_ITEM_ID, AA.INV_LOT_ID AS CONFIG_CODE, PRD.EFFDT
        FROM PS_CM_PRODCOSTH PRD,
        (SELECT * FROM
        (SELECT DISTINCT 'MSTRX' AS BUSINESS_UNIT, INV_ITEM_ID,INV_LOT_ID
        FROM PS_PHYSICAL_INV WHERE INV_ITEM_ID IN (${formattedValues1}) -- Assuming PS_PHYSICAL_INV is a public view or in default schema
        AND QTY_BASE>0) A 
        WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE FROM PS_CM_PRODCOSTH B WHERE INV_ITEM_ID IN (${formattedValues1})
        AND A.BUSINESS_UNIT = B.BUSINESS_UNIT
        AND A.INV_ITEM_ID = B.INV_ITEM_ID
        AND A.INV_LOT_ID = B.CONFIG_CODE)) AA 
        WHERE PRD.BUSINESS_UNIT = AA.BUSINESS_UNIT
        AND PRD.INV_ITEM_ID = AA.INV_ITEM_ID
        AND PRD.CONFIG_CODE = ' '
        AND PRD.EFFDT = (SELECT MAX(EFFDT) FROM
        PS_CM_PRODCOSTH B
        WHERE B.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
        AND AA.INV_ITEM_ID = B.INV_ITEM_ID)) A 

        WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE, B.EFFDT FROM PS_CM_PRODCOSTH B WHERE INV_ITEM_ID IN (${formattedValues1}) 
        AND A.BUSINESS_UNIT = B.BUSINESS_UNIT
        AND A.INV_ITEM_ID = B.INV_ITEM_ID
        AND A.EFFDT = B.EFFDT
        AND A.CONFIG_CODE = B.CONFIG_CODE);`;
    const prodCostInsertCountQuery = `SELECT count(*) as COUNT FROM
        (SELECT DISTINCT PRD.BUSINESS_UNIT, PRD.INV_ITEM_ID, AA.INV_LOT_ID AS CONFIG_CODE, PRD.EFFDT,PRD.COST_ELEMENT, PRD.TL_COST, PRD.LL_COST, PRD.TRANSACTION_GROUP
        FROM PS_CM_PRODCOST PRD,
        (SELECT * FROM
        (SELECT DISTINCT 'MSTRX' AS BUSINESS_UNIT, INV_ITEM_ID,INV_LOT_ID
        FROM PS_PHYSICAL_INV WHERE INV_ITEM_ID IN (${formattedValues1}) -- Assuming public view
        AND QTY_BASE>0) Z --TO GET WHERE PARTS ARE IN STOCK
        WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE FROM PS_CM_PRODCOST B WHERE INV_ITEM_ID IN (${formattedValues1})
        AND Z.BUSINESS_UNIT = B.BUSINESS_UNIT
        AND Z.INV_ITEM_ID = B.INV_ITEM_ID
        AND Z.INV_LOT_ID = B.CONFIG_CODE)) AA --TO GET WHERE THEY AREN'T CREATED AT MSTRX
        WHERE PRD.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
        AND PRD.BUSINESS_UNIT = AA.BUSINESS_UNIT
        AND PRD.INV_ITEM_ID = AA.INV_ITEM_ID
        AND PRD.EFFDT = (SELECT MAX(EFFDT) FROM
        PS_CM_PRODCOST B
        WHERE B.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT'
        AND AA.INV_ITEM_ID = B.INV_ITEM_ID
        AND PRD.CONFIG_CODE = ' '
        )) A

        WHERE NOT EXISTS (SELECT 'YOUR_BUSINESS_UNIT', B.INV_ITEM_ID, B.CONFIG_CODE, B.EFFDT, B.COST_ELEMENT FROM PS_CM_PRODCOST B WHERE INV_ITEM_ID IN (${formattedValues1})
        AND A.BUSINESS_UNIT = B.BUSINESS_UNIT
        AND A.INV_ITEM_ID = B.INV_ITEM_ID
        AND A.EFFDT = B.EFFDT
        AND A.CONFIG_CODE = B.CONFIG_CODE
        AND A.COST_ELEMENT = B.COST_ELEMENT);`;
    const configuredProdCostInsertCountQuery = `SELECT COUNT(*) as COUNT
        FROM YOUR_SCHEMA.PS_CM_PRODCOST BASE,

        (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT
        FROM YOUR_SCHEMA.PS_PHYSICAL_INV A,
        YOUR_SCHEMA.PS_MASTER_ITEM_TBL B
        WHERE A.QTY_BASE >0
        AND A.INV_ITEM_ID IN (${formattedValues1})
        AND A.INV_ITEM_ID = B.INV_ITEM_ID
        AND B.SETID = 'YOUR_SET_ID'
        AND B.CFG_CODE_OPT = 'Y'
        AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM YOUR_SCHEMA.PS_CM_PRODCOSTH Z
        WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT
        AND A.INV_ITEM_ID = Z.INV_ITEM_ID
        AND A.INV_LOT_ID = Z.CONFIG_CODE)
        AND A.BUSINESS_UNIT IN (SELECT BUSINESS_UNIT FROM YOUR_SCHEMA.PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS

        WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
        AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID
        AND BASE.CONFIG_CODE = ' '
        AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM
        YOUR_SCHEMA.PS_CM_PRODCOSTH BB
        WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
        AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID
        AND BB.CONFIG_CODE = ' ')
        ;`;
    const configuredProdCostHeaderInsertCountQuery = `SELECT COUNT(*) as COUNT
        FROM PS_CM_PRODCOST BASE,

        (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT
        FROM PS_PHYSICAL_INV A,
        PS_MASTER_ITEM_TBL B -- Assuming public view
        WHERE A.QTY_BASE >0
        AND A.INV_ITEM_ID IN (${formattedValues1})
        AND A.INV_ITEM_ID = B.INV_ITEM_ID
        AND B.SETID = 'YOUR_SET_ID'
        AND B.CFG_CODE_OPT = 'Y'
        AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM PS_CM_PRODCOSTH Z
        WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT
        AND A.INV_ITEM_ID = Z.INV_ITEM_ID
        AND A.INV_LOT_ID = Z.CONFIG_CODE)
        AND A.BUSINESS_UNIT IN (SELECT BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS

        WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
        AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID
        AND BASE.CONFIG_CODE = ' '
        AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM
        PS_CM_PRODCOSTH BB
        WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT
        AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID
        AND BB.CONFIG_CODE = ' ')`;
    const masterItemUpdateCountQuery = `SELECT COUNT(*) AS COUNT FROM PS_MASTER_ITEM_TBL WHERE INV_ITEM_ID IN (${formattedValues1}) AND (LOT_CONTROL = 'N' OR CFG_CODE_OPT = 'N' OR CFG_COST_OPT = 'N');`; // Assuming public view
    const lotControlUpdateCountQuery = `SELECT count(*) as COUNT from YOUR_SCHEMA.ps_lot_control_inv where inv_item_id in (${formattedValues1}) and QTY_ONHAND > 0 and CONFIG_LOT_ASSIGN = 'N';`;

    try {
        console.log('Executing 7.53 Queries...');
        const invCostTypeResults = await connection1.query(invCostTypeQuery);
        const buItemsInsertCountResults = await connection1.query(buItemsInsertCountQuery);
        const defaultLocationInsertCountResults = await connection1.query(defaultLocationInsertCountQuery);
        const prodCostHeaderInsertCountResults = await connection1.query(prodCostHeaderInsertCountQuery);
        const prodCostInsertCountResults = await connection1.query(prodCostInsertCountQuery);
        const configuredProdCostInsertCountResults = await connection1.query(configuredProdCostInsertCountQuery);
        const configuredProdCostHeaderInsertCountResults = await connection1.query(configuredProdCostHeaderInsertCountQuery);
        const masterItemUpdateCountResults = await connection1.query(masterItemUpdateCountQuery);
        const lotControlUpdateCountResults = await connection1.query(lotControlUpdateCountQuery);
        console.log('7.53 queries complete.');

        return [invCostTypeResults, buItemsInsertCountResults, defaultLocationInsertCountResults, prodCostHeaderInsertCountResults, prodCostInsertCountResults, configuredProdCostInsertCountResults, configuredProdCostHeaderInsertCountResults, masterItemUpdateCountResults, lotControlUpdateCountResults];
    } catch (error) {
        console.error('Error executing query:', error);
        throw error;
    } finally {
        await connection1.close();
        console.log('Connection closed');
    }
}

function handleExclusions(results, itemsToExclude, excelExportData) { // Keep this function as is
    const [componentQty, allocQty, physicalInventory, jobInFlight] = results;

    if (jobInFlight.length > 0) {
        excelExportData.jobsInFlight = jobInFlight.flat();
        jobInFlight.forEach(item => itemsToExclude.add(String(item.INV_ITEM_ID)));
        console.log('Jobs in flight found, items excluded.');
    }

    if (physicalInventory.length > 0) {
        const aggregatedInventory = physicalInventory.reduce((acc, item) => {
            const key = `${item.BUSINESS_UNIT}|${item.INV_ITEM_ID}`;
            const qty = parseFloat(item.QTY_BASE) || 0;
            if (!acc[key]) {
                acc[key] = { BUSINESS_UNIT: item.BUSINESS_UNIT, INV_ITEM_ID: item.INV_ITEM_ID, QTY_BASE: 0 };
            }
            acc[key].QTY_BASE += qty;
            return acc;
        }, {});
        excelExportData.physicalInventory = Object.values(aggregatedInventory);
        physicalInventory.forEach(item => itemsToExclude.add(String(item.INV_ITEM_ID)));
        console.log('Physical inventory found, items excluded.');
    }

    if (allocQty.length > 0) {
        const aggregatedAlloc = allocQty.reduce((acc, item) => {
            const qty = parseFloat(item.FAS_QTY_ALLOC) || 0;
            if (!acc[item.INV_ITEM_ID]) {
                acc[item.INV_ITEM_ID] = { INV_ITEM_ID: item.INV_ITEM_ID, FAS_QTY_ALLOC: 0 };
            }
            acc[item.INV_ITEM_ID].FAS_QTY_ALLOC += qty;
            return acc;
        }, {});
        excelExportData.allocated = Object.values(aggregatedAlloc);
        allocQty.forEach(item => itemsToExclude.add(String(item.INV_ITEM_ID)));
        console.log('Allocated inventory found, items excluded.');
    }

    if (componentQty.length > 0) {
        const aggregatedComponents = componentQty.reduce((acc, item) => {
            const key = `${item.BUSINESS_UNIT}|${item.COMPONENT_ID}`;
            const qty = parseFloat(item.ISSUE_QTY) || 0;
            if (!acc[key]) {
                acc[key] = { BUSINESS_UNIT: item.BUSINESS_UNIT, INV_ITEM_ID: item.COMPONENT_ID, ISSUE_QTY: 0 };
            }
            acc[key].ISSUE_QTY += qty;
            return acc;
        }, {});
        excelExportData.components = Object.values(aggregatedComponents);
        componentQty.forEach(item => itemsToExclude.add(String(item.COMPONENT_ID)));
        console.log('Component quantity found, items excluded.');
    }
}

function generateSqlStatements(queryResults, formattedValues) { // Keep this function as is
    const {
        costMethod7, copyItem1, copyItem2, prodCostH, prodCost, prodCost1, prodCostH1, configFlag, lotCtrlId75,
        costMethod9, lotCtrlId, prodCostH91, prodcost91, copyCostTo91, copyCostTo912, configFlag91
    } = queryResults;

    const copySqlResults75 = [];
    const copySqlResults91 = [];

    // This check is important to ensure all data is available before generating SQL
    if (!(costMethod7 && costMethod9 && lotCtrlId && copyItem1 && copyItem2 && prodCostH && prodCost &&
        prodCost1 && prodCostH1 && prodCostH91 && prodcost91 && copyCostTo91 && copyCostTo912 && configFlag && lotCtrlId75 && configFlag91)) {
        console.log("One or more query results were missing. Skipping SQL generation.");
        return { copySqlResults75, copySqlResults91 };
    }

    if (copyItem1[0].COUNT > 0) {
        copySqlResults75.push(`INSERT INTO YOUR_SCHEMA.PS_BU_ITEMS_INV --row count ${JSON.stringify(copyItem1[0].COUNT)}\nSELECT ab.* FROM (SELECT /*+ USE_NL (a,b)*/ C.BUSINESS_UNIT, A.INV_ITEM_ID, '' AS LAST_ADJUSTMENT, A.LAST_ORDER, '' AS LAST_ORDER_DATE, '' AS LAST_PUTAWAY_DATE, 0 AS QTY_AVAILABLE, 0 AS QTY_RESERVED, 0 AS QTY_OWNED, 0 AS QTY_ONHAND, ' ' AS LAST_DEMAND_CALC, A.LAST_MO_DEMAND, A.LAST_QTR_DEMAND, A.LAST_2QTR_DEMAND, A.LAST_ANNUAL_DEMAND, A.LAST_UD_DEMAND, '' AS LAST_DEMAND_DATE, A.REPLENISH_CLASS, A.REPL_CALC_PERIOD, A.REPLENISH_LEAD, A.HISTORICAL_LEAD, A.PROJECTED_LEAD, A.SAFETY_STOCK, A.STOCKOUT_RATE, 0 AS REORDER_POINT, 0 AS REORDER_QTY, A.QTY_IUT_PAR, A.EOQ, A.AOQ, A.FOQ, 0 AS QTY_MAXIMUM, A.DAYS_SUPPLY, A.ORDER_MULTIPLE, A.SAFETY_LEAD_TIME, A.TARGET_LEVEL, A.EXCESS_BU, A.LAST_ISS_EXCESS, A.PLANNED_LOSS, A.USE_UP_QOH, A.INSPECT_TIME, A.DOCK_TO_STOCK, A.COST_ELEMENT, A.COST_GROUP_CD, SYSDATE AS LAST_CYCLE_COUNT, '' AS LAST_PIT_COUNT, '' AS LAST_UTIL_REVIEW, '' AS NEXT_UTIL_REVIEW, A.RELATED_ITEM_ID, A.ROPC_INSTANCE, A.ROPC_STATUS, A.SSTC_INSTANCE, A.SSTC_STATUS, A.EOQC_INSTANCE, A.EOQC_STATUS, A.HLDC_INSTANCE, A.HLDC_STATUS, A.ANNDM_INSTANCE, A.ANNDM_STATUS, A.CYCLE_INSTANCE, 'Y' AS NO_REPLENISH_FLG, A.INCL_WIP_QTY_FLG, A.SOURCE_CODE, 'N' AS PHANTOM_ITEM_FLAG, A.BOM_USAGE, SYSDATE AS DT_TIMESTAMP, A.LAST_PRICE_PAID, A.AVERAGE_COST, A.CURRENT_COST, A.DFLT_ACTUAL_COST, A.EXCESS_INVENTORY, A.REVISION_CONTROL, A.ISSUE_METHOD, A.STAGED_DATE_FLAG, A.ISSUE_MULTIPLE, A.REPLENISH_POINT, A.WIP_MIN_QTY, A.PLANNER_CD, A.YIELD_CALC_FLG, A.PRDN_AREA_CODE, A.TRANSIT_COST_TYP, A.UOM_CONV_FLAG, A.MASTER_RTG_OPT, A.REF_ROUTING_ITEM, A.STD_PACK_UOM, A.FORECAST_ITEM_FLAG, A.COUNTRY_IST_ORIGIN, A.IST_REGION_ORIGIN FROM YOUR_SCHEMA.PS_BU_ITEMS_INV A, YOUR_SCHEMA.PS_INV_ITEMS B, (SELECT X.BUSINESS_UNIT AS BUSINESS_UNIT FROM YOUR_SCHEMA.PS_BUS_UNIT_TBL_IN X WHERE X.IBU_GROUP = 'YOUR_IBU_GROUP' AND X.BU_STATUS = '1') C WHERE A.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT' AND b.SETID = 'YOUR_SET_ID' AND A.INV_ITEM_ID = B.INV_ITEM_ID AND B.EFFDT = (SELECT MAX (B_ED.EFFDT) FROM PS_INV_ITEMS B_ED WHERE B.SETID = B_ED.SETID AND B.INV_ITEM_ID = B_ED.INV_ITEM_ID AND B_ED.EFFDT <= SYSDATE) AND A.INV_ITEM_ID IN (${formattedValues})) ab WHERE NOT EXISTS (SELECT INV.INV_ITEM_ID, INV.BUSINESS_UNIT FROM YOUR_SCHEMA.PS_BU_ITEMS_INV INV WHERE INV.INV_ITEM_ID IN (${formattedValues}) AND (INV.BUSINESS_UNIT IN (SELECT Z.BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN Z WHERE Z.IBU_GROUP = 'YOUR_IBU_GROUP' AND Z.BU_STATUS = '1')) AND INV.BUSINESS_UNIT = AB.BUSINESS_UNIT AND INV.INV_ITEM_ID = AB.INV_ITEM_ID);`);
    }
    if (copyItem2[0].COUNT > 0) {
        copySqlResults75.push(`INSERT INTO YOUR_SCHEMA.PS_DEFAULT_LOC_INV --row count ${JSON.stringify(copyItem2[0].COUNT)}\nSELECT VW.BUSINESS_UNIT, DL.INV_ITEM_ID, DL.DEF_LOC_TYPE, DL.STORAGE_AREA, DL.STOR_LEVEL_1, DL.STOR_LEVEL_2, DL.STOR_LEVEL_3, DL.STOR_LEVEL_4 FROM YOUR_SCHEMA.PS_DEFAULT_LOC_INV DL, YOUR_SCHEMA.PS_BUS_UNIT_TBL_IN VW WHERE NOT EXISTS ( SELECT BUSINESS_UNIT, INV_ITEM_ID, DEF_LOC_TYPE FROM YOUR_SCHEMA.PS_DEFAULT_LOC_INV DL2 WHERE DL2.BUSINESS_UNIT = VW.BUSINESS_UNIT AND DL.INV_ITEM_ID = DL2.INV_ITEM_ID) AND DL.BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT' AND VW.IBU_GROUP = 'YOUR_IBU_GROUP' AND VW.BU_STATUS = '1' AND DL.INV_ITEM_ID IN (${formattedValues});`);
    }

    if (prodCostH[0].COUNT > 0 && prodCostH91[0].COUNT > 0) {
        const sql = `INSERT INTO PS_CM_PRODCOSTH --row count ${JSON.stringify(prodCostH[0].COUNT)}\nSELECT * FROM (SELECT DISTINCT PRD.BUSINESS_UNIT, PRD.INV_ITEM_ID, AA.INV_LOT_ID AS CONFIG_CODE, PRD.EFFDT FROM PS_CM_PRODCOSTH PRD, (SELECT * FROM (SELECT DISTINCT 'MSTRX' AS BUSINESS_UNIT, INV_ITEM_ID,INV_LOT_ID FROM PS_PHYSICAL_INV WHERE INV_ITEM_ID IN (${formattedValues}) AND QTY_BASE>0) A WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE FROM PS_CM_PRODCOSTH B WHERE INV_ITEM_ID IN (${formattedValues}) AND A.BUSINESS_UNIT = B.BUSINESS_UNIT AND A.INV_ITEM_ID = B.INV_ITEM_ID AND A.INV_LOT_ID = B.CONFIG_CODE)) AA WHERE PRD.BUSINESS_UNIT = AA.BUSINESS_UNIT AND PRD.INV_ITEM_ID = AA.INV_ITEM_ID AND PRD.CONFIG_CODE = ' ' AND PRD.EFFDT = (SELECT MAX(EFFDT) FROM PS_CM_PRODCOSTH B WHERE B.BUSINESS_UNIT = 'MSTRX' AND AA.INV_ITEM_ID = B.INV_ITEM_ID)) A WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE, B.EFFDT FROM PS_CM_PRODCOSTH B WHERE INV_ITEM_ID IN (${formattedValues}) AND A.BUSINESS_UNIT = B.BUSINESS_UNIT AND A.INV_ITEM_ID = B.INV_ITEM_ID AND A.EFFDT = B.EFFDT AND A.CONFIG_CODE = B.CONFIG_CODE);`;
        if (prodCost[0].COUNT > 0) copySqlResults75.push(sql);
        if (prodcost91[0].COUNT > 0) copySqlResults91.push(sql.replace(`--row count ${JSON.stringify(prodCostH[0].COUNT)}`, `--row count ${JSON.stringify(prodCostH91[0].COUNT)}`));
    }

    if (prodCost[0].COUNT > 0 && prodcost91[0].COUNT > 0) {
        const sql = `INSERT INTO PS_CM_PRODCOST --row count ${JSON.stringify(prodCost[0].COUNT)}\nSELECT * FROM (SELECT DISTINCT PRD.BUSINESS_UNIT, PRD.INV_ITEM_ID, AA.INV_LOT_ID AS CONFIG_CODE, PRD.EFFDT,PRD.COST_ELEMENT, PRD.TL_COST, PRD.LL_COST, PRD.TRANSACTION_GROUP FROM PS_CM_PRODCOST PRD, (SELECT * FROM (SELECT DISTINCT 'MSTRX' AS BUSINESS_UNIT, INV_ITEM_ID,INV_LOT_ID FROM PS_PHYSICAL_INV WHERE INV_ITEM_ID IN (${formattedValues}) AND QTY_BASE>0) Z WHERE NOT EXISTS (SELECT B.BUSINESS_UNIT, B.INV_ITEM_ID, B.CONFIG_CODE FROM PS_CM_PRODCOST B WHERE INV_ITEM_ID IN (${formattedValues}) AND Z.BUSINESS_UNIT = B.BUSINESS_UNIT AND Z.INV_ITEM_ID = B.INV_ITEM_ID AND Z.INV_LOT_ID = B.CONFIG_CODE)) AA WHERE PRD.BUSINESS_UNIT = 'MSTRX' AND PRD.BUSINESS_UNIT = AA.BUSINESS_UNIT AND PRD.INV_ITEM_ID = AA.INV_ITEM_ID AND PRD.EFFDT = (SELECT MAX(EFFDT) FROM PS_CM_PRODCOST B WHERE B.BUSINESS_UNIT = 'MSTRX' AND AA.INV_ITEM_ID = B.INV_ITEM_ID AND PRD.CONFIG_CODE = ' ')) A WHERE NOT EXISTS (SELECT 'MSTRX', B.INV_ITEM_ID, B.CONFIG_CODE, B.EFFDT, B.COST_ELEMENT FROM PS_CM_PRODCOST B WHERE INV_ITEM_ID IN (${formattedValues}) AND A.BUSINESS_UNIT = B.BUSINESS_UNIT AND A.INV_ITEM_ID = B.INV_ITEM_ID AND A.EFFDT = B.EFFDT AND A.CONFIG_CODE = B.CONFIG_CODE AND A.COST_ELEMENT = B.COST_ELEMENT);`;
        if (prodCost[0].COUNT > 0) copySqlResults75.push(sql);
        if (prodcost91[0].COUNT > 0) copySqlResults91.push(sql.replace(`--row count ${JSON.stringify(prodCost[0].COUNT)}`, `--row count ${JSON.stringify(prodcost91[0].COUNT)}`));
    }

    if (prodCost1[0].COUNT > 0) {
        copySqlResults75.push(`INSERT INTO PS_CM_PRODCOST --row count ${JSON.stringify(prodCost1[0].COUNT)}\nSELECT BASE.BUSINESS_UNIT, BASE.INV_ITEM_ID, PARTS.NEW_LOT AS CONFIG_CODE, BASE.EFFDT, BASE.COST_ELEMENT, BASE.TL_COST, BASE.LL_COST, BASE.TRANSACTION_GROUP FROM PS_CM_PRODCOST BASE, (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT FROM PS_PHYSICAL_INV A, PS_MASTER_ITEM_TBL B WHERE A.QTY_BASE >0 AND A.INV_ITEM_ID IN (${formattedValues}) AND A.INV_ITEM_ID = B.INV_ITEM_ID AND B.SETID = 'YOUR_SET_ID' AND B.CFG_CODE_OPT = 'Y' AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM PS_CM_PRODCOSTH Z WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT AND A.INV_ITEM_ID = Z.INV_ITEM_ID AND A.INV_LOT_ID = Z.CONFIG_CODE) AND A.BUSINESS_UNIT IN (SELECT BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID AND BASE.CONFIG_CODE = ' ' AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM PS_CM_PRODCOSTH BB WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID AND BB.CONFIG_CODE = ' ');`);
    }

    if (prodCostH1[0].COUNT > 0) {
        copySqlResults75.push(`INSERT INTO PS_CM_PRODCOSTH --row count ${JSON.stringify(prodCostH1[0].COUNT)}\nSELECT DISTINCT BASE.BUSINESS_UNIT, BASE.INV_ITEM_ID, PARTS.NEW_LOT AS CONFIG_CODE, BASE.EFFDT FROM PS_CM_PRODCOST BASE, (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT FROM PS_PHYSICAL_INV A, PS_MASTER_ITEM_TBL B WHERE A.QTY_BASE >0 AND A.INV_ITEM_ID IN (${formattedValues}) AND A.INV_ITEM_ID = B.INV_ITEM_ID AND B.SETID = 'YOUR_SET_ID' AND B.CFG_CODE_OPT = 'Y' AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM PS_CM_PRODCOSTH Z WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT AND A.INV_ITEM_ID = Z.INV_ITEM_ID AND A.INV_LOT_ID = Z.CONFIG_CODE) AND A.BUSINESS_UNIT IN (SELECT BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID AND BASE.CONFIG_CODE = ' ' AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM PS_CM_PRODCOSTH BB WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID AND BB.CONFIG_CODE = ' ');`);
    }

    if (copyCostTo91[0].COUNT > 0) {
        copySqlResults91.push(`INSERT INTO PS_CM_PRODCOST --row count ${JSON.stringify(copyCostTo91[0].COUNT)}\nSELECT BASE.BUSINESS_UNIT, BASE.INV_ITEM_ID, PARTS.NEW_LOT AS CONFIG_CODE, BASE.EFFDT, BASE.COST_ELEMENT, BASE.TL_COST, BASE.LL_COST, BASE.TRANSACTION_GROUP FROM PS_CM_PRODCOST BASE, (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT FROM PS_PHYSICAL_INV A, PS_MASTER_ITEM_TBL B WHERE A.QTY_BASE >0 AND A.INV_ITEM_ID IN (${formattedValues}) AND A.INV_ITEM_ID = B.INV_ITEM_ID AND B.SETID = 'YOUR_SET_ID' AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM PS_CM_PRODCOSTH Z WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT AND A.INV_ITEM_ID = Z.INV_ITEM_ID AND A.INV_LOT_ID = Z.CONFIG_CODE) AND A.BUSINESS_UNIT NOT IN (SELECT BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID AND BASE.CONFIG_CODE = ' ' AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM PS_CM_PRODCOST BB WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID AND BB.CONFIG_CODE = ' ');`);
    }

    if (copyCostTo912[0].COUNT > 0) {
        copySqlResults91.push(`INSERT INTO PS_CM_PRODCOSTH --row count ${JSON.stringify(copyCostTo912[0].COUNT)}\nSELECT DISTINCT BASE.BUSINESS_UNIT, BASE.INV_ITEM_ID, PARTS.NEW_LOT AS CONFIG_CODE, BASE.EFFDT FROM PS_CM_PRODCOST BASE, (SELECT DISTINCT A.BUSINESS_UNIT, A.INV_ITEM_ID, A.INV_LOT_ID AS NEW_LOT FROM PS_PHYSICAL_INV A, PS_MASTER_ITEM_TBL B WHERE A.QTY_BASE >0 AND A.INV_ITEM_ID IN (${formattedValues}) AND A.INV_ITEM_ID = B.INV_ITEM_ID AND B.SETID = 'YOUR_SET_ID' AND NOT EXISTS (SELECT Z.BUSINESS_UNIT, Z.INV_ITEM_ID, Z.CONFIG_CODE FROM PS_CM_PRODCOSTH Z WHERE A.BUSINESS_UNIT = Z.BUSINESS_UNIT AND A.INV_ITEM_ID = Z.INV_ITEM_ID AND A.INV_LOT_ID = Z.CONFIG_CODE) AND A.BUSINESS_UNIT NOT IN (SELECT BUSINESS_UNIT FROM PS_BUS_UNIT_TBL_IN WHERE IBU_GROUP = 'YOUR_IBU_GROUP' AND BU_STATUS = '1')) PARTS WHERE BASE.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = PARTS.INV_ITEM_ID AND BASE.CONFIG_CODE = ' ' AND BASE.EFFDT = (SELECT MAX(EFFDT) FROM PS_CM_PRODCOST BB WHERE BB.BUSINESS_UNIT = PARTS.BUSINESS_UNIT AND BASE.INV_ITEM_ID = BB.INV_ITEM_ID AND BB.CONFIG_CODE = ' ');`);
    }

    if (configFlag[0].COUNT > 0) {
        copySqlResults75.push(`UPDATE PS_MASTER_ITEM_TBL SET LOT_CONTROL = 'Y', CFG_CODE_OPT = 'Y', CFG_COST_OPT = 'Y' --row count ${JSON.stringify(configFlag[0].COUNT)}\nWHERE INV_ITEM_ID IN (${formattedValues}) AND (LOT_CONTROL = 'N' OR CFG_CODE_OPT = 'N' OR CFG_COST_OPT = 'N');`);
    }
    if (configFlag91[0].COUNT > 0) {
        copySqlResults91.push(`UPDATE PS_MASTER_ITEM_TBL SET LOT_CONTROL = 'Y', CFG_CODE_OPT = 'Y', CFG_COST_OPT = 'Y' --row count ${JSON.stringify(configFlag91[0].COUNT)}\nWHERE INV_ITEM_ID IN (${formattedValues}) AND (LOT_CONTROL = 'N' OR CFG_CODE_OPT = 'N' OR CFG_COST_OPT = 'N');`);
    }

    if (lotCtrlId && lotCtrlId[0].COUNT > 0 && lotCtrlId75 && lotCtrlId75[0].COUNT > 0) {
        const sql = `UPDATE YOUR_SCHEMA.PS_lot_control_inv inv -- row count for ${JSON.stringify(lotCtrlId[0].COUNT)}\nSET inv.CONFIG_CODE = inv.INV_LOT_ID, inv.CONFIG_LOT_ASSIGN = 'Y'\nWHERE inv_item_id in (${formattedValues}) and QTY_ONHAND > 0 and CONFIG_LOT_ASSIGN = 'N';`;
        if (lotCtrlId[0].COUNT > 0) copySqlResults91.push(sql);
        if (lotCtrlId75[0].COUNT > 0) copySqlResults75.push(sql.replace(`-- row count for ${JSON.stringify(lotCtrlId[0].COUNT)}`, `-- row count for ${JSON.stringify(lotCtrlId75[0].COUNT)}`));
    }

    return { copySqlResults75, copySqlResults91 };
}

function createExcelWorkbook(data) {
    const workbook = xlsx.utils.book_new();
    if (data.jobsInFlight && data.jobsInFlight.length > 0) {
        xlsx.utils.book_append_sheet(workbook, xlsx.utils.json_to_sheet(data.jobsInFlight), 'Jobs In Flight');
    }
    if (data.physicalInventory && data.physicalInventory.length > 0) {
        xlsx.utils.book_append_sheet(workbook, xlsx.utils.json_to_sheet(data.physicalInventory), 'Physical Inventory');
    }
    if (data.allocated && data.allocated.length > 0) {
        xlsx.utils.book_append_sheet(workbook, xlsx.utils.json_to_sheet(data.allocated), 'Inventory Allocated');
    }
    if (data.components && data.components.length > 0) {
        xlsx.utils.book_append_sheet(workbook, xlsx.utils.json_to_sheet(data.components), 'Component Quantity');
    }
    return workbook.SheetNames.length > 0 ? workbook : null;
}

// Main function
async function processItemIds(itemIds) {
    let columnAValues = [...new Set(itemIds)]; // Deduplicate

    // --- 1. Pre-checks for exclusions ---
    const excelExportData = {};
    const itemsToExclude = new Set();
    const exclusionCheckResults = await queryOracleDBCheck(columnAValues);
    handleExclusions(exclusionCheckResults, itemsToExclude, excelExportData);

    // --- 2. Filter items and prepare for main queries ---
    console.log('Items to exclude:', itemsToExclude);
    const finalFilteredValues = columnAValues.filter(value => !itemsToExclude.has(value));
    console.log(`Initial items: ${columnAValues.length}, After filtering: ${finalFilteredValues.length}`);

    if (finalFilteredValues.length === 0) {
        console.log('All items were filtered out. No SQL to generate.');
        // Return empty SQL and the exclusion data
        const excelWorkbook = createExcelWorkbook(excelExportData);
        return { sql75: [], sql91: [], excelWorkbook };
    }

    const formattedValues1 = formatValues(finalFilteredValues.map(v => String(v).replace(/'/g, "''")));
    console.log('Formatted values for queries: ', formattedValues1);

    // --- 3. Run main queries ---
    const [
        [costMethod7, copyItem1, copyItem2, prodCostH, prodCost, prodCost1, prodCostH1, configFlag, lotCtrlId75],
        [costMethod9, lotCtrlId, prodCostH91, prodcost91, copyCostTo91, copyCostTo912,configFlag91]
    ] = await Promise.all([
        queryOracleDB1(formattedValues1),
        queryOracleDB(formattedValues1)
    ]);

    // --- 4. Process query results and generate SQL ---
    const actualCostItems = [];
    let finalValuesForSql = finalFilteredValues;
    
    if (costMethod9 && costMethod9.length > 0) {
        if (costMethod9.length > 0) {
            const actualCostItems9 = costMethod9.filter(item => item.CM_PROFILE_ID === 'ACTLOT');
            if (actualCostItems9.length > 0) {
                actualCostItems.push(actualCostItems9);
                finalValuesForSql = removeMatchingValues(finalValuesForSql, actualCostItems9);
            }
        }
    }

    if (costMethod7 && costMethod7.length > 0) {
        if (costMethod7.length > 0) {
            const actualCostItems7 = costMethod7.filter(item => item.INV_COST_TYPE === '5');
            if (actualCostItems7.length > 0) {
                actualCostItems.push(actualCostItems7);
                finalValuesForSql = removeMatchingValues(finalValuesForSql, actualCostItems7);
            }
        }
    }

    const finalFormattedValues = formatValues(finalValuesForSql.map(v => String(v).replace(/'/g, "''")));

    const { copySqlResults75, copySqlResults91 } = generateSqlStatements({
        costMethod7, copyItem1, copyItem2, prodCostH, prodCost, prodCost1, prodCostH1, configFlag, lotCtrlId75,
        costMethod9, lotCtrlId, prodCostH91, prodcost91, copyCostTo91, copyCostTo912, configFlag91
    }, finalFormattedValues);

    // --- 5. Write all output files ---
    const excelWorkbook = createExcelWorkbook(excelExportData);

    return { sql75: copySqlResults75, sql91: copySqlResults91, excelWorkbook };
}

// Export the main processing function
module.exports = { processItemIds };

// If this file is run directly, execute the old logic (optional, but good for testing)
if (require.main === module) {
    const excelFilePath = path.join(__dirname, 'ItemIDs.xlsx');
    const items = readExcelColumnA(excelFilePath);
    processItemIds(items).then(() => console.log('Processing complete from direct run.'));
}
