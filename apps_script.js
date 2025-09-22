const SHEET_ID = '1-nTme40Geh5FKO1-ltot0No43saU0X4i9iKgjwPzGAM';
function doPost(e) {
    const sheetDoc = SpreadsheetApp.openById(SHEET_ID);
    SpreadsheetApp.setActiveSpreadsheet(sheetDoc);
    const worksheet = sheetDoc.getSheetByName("ThreadNotifs");
    const data = JSON.parse(e.postData.contents);

    if (data.mode == "grab") {
        updateNotifRow(sheetDoc, data.data.tags);
        createUpdateFunction(
            'AccountInfo',
            (dataRow) => [dataRow.AccountID, dataRow.ParentID, dataRow.GroupID, dataRow.PostByName],
            { primary: { key: 'accountData', largeKey: 'accountData' } }
        )(sheetDoc, data.data.accounts);
        createUpdateFunction(
            'ThreadInfo',
            (dataRow) => [dataRow.ThreadID, dataRow.ThreadName, dataRow.ThreadDescription, dataRow.ForumID, dataRow.ForumName, dataRow.ThreadParticipants.toString()],
            { primary: { key: 'threadData', largeKey: 'threadData' } }
        )(sheetDoc, data.data.thread);
        createUpdateFunction(
            'PostInfo',
            (dataRow) => [dataRow.PostID, dataRow.PostedByID, dataRow.PostWordCount, dataRow.PostThreadID, dataRow.PostDate],
            { primary: { key: 'threadData', largeKey: 'threadData' } }
        )(sheetDoc, data.data.posts);
    } else {
        const statusMap = {
            skip: "Replied",
            close: "Completed",
            open: "New",
            archive: "Archive"
        };
        updateStatusByBaseID(worksheet, data.data, statusMap[data.mode]);
    }

    return ContentService.createTextOutput(JSON.stringify({ message: "done" }));
}

function updateStatusByBaseID(sheet, baseID, status) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();

    if (lastRow <= 1) {
        console.log(`No data found in sheet for BaseID: ${baseID}`);
        return false;
    }

    // Get all data to search for the BaseID
    const allData = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = allData[0];
    const baseIDColumn = headers.indexOf('BaseID');
    const statusColumn = 13; // Status column is at index 13 (column N)

    if (baseIDColumn === -1) {
        console.log('BaseID column not found in sheet');
        return false;
    }

    // Find the row with matching BaseID
    for (let i = 1; i < allData.length; i++) {
        if (allData[i][baseIDColumn] === baseID) {
            const rowNumber = i + 1; // Convert to 1-based row number
            const currentStatus = allData[i][statusColumn];

            if (currentStatus !== status) {
                const statusRange = sheet.getRange(rowNumber, statusColumn + 1); // +1 for 1-based column
                statusRange.setValue(status);
                console.log(`Updated BaseID ${baseID} from "${currentStatus}" to "${status}" at row ${rowNumber}`);
                return true;
            } else {
                console.log(`BaseID ${baseID} already has status "${status}"`);
                return false;
            }
        }
    }

    console.log(`BaseID ${baseID} not found in sheet`);
    return false;
}

function parseToObject(data) {
    const headers = data[0];
    let formattedObject = {};
    for (const row of data) {
        let obj = {};
        for (const [i, header] of Object.entries(headers)) {
            obj[header] = row[i];
        }
        formattedObject[row[0]] = obj;
    }
    return formattedObject;
};



function loadSheetInBatches(worksheet, batchSize = 1000) {
    const lastRow = worksheet.getLastRow();
    const lastCol = worksheet.getLastColumn();
    if (lastRow <= 1) {
        return {};
    }
    let allData = [];
    const headers = worksheet.getRange(1, 1, 1, lastCol).getValues()[0];
    allData.push(headers);
    for (let startRow = 2; startRow <= lastRow; startRow += batchSize) {
        const numRows = Math.min(batchSize, lastRow - startRow + 1);
        const batchData = worksheet.getRange(startRow, 1, numRows, lastCol).getValues();
        allData.push(...batchData);
    }
    return parseToObject(allData);
}

function createUpdateFunction(sheetName, rowBuilder, cacheConfig) {
    return function (sheetDoc, data) {
        const sheet = sheetDoc.getSheetByName(sheetName);
        let hasChanges = false;
        const { allData, lastRow, lastCol } = loadAllSheetData(sheet);
        if (allData.length === 0) {
            for (const dataRow of data) {
                const row = rowBuilder(dataRow);
                sheet.appendRow(row);
                hasChanges = true;
            }
        } else {
            const [idMap] = buildLookupMaps(allData, [0]);
            const batchUpdates = [];
            for (const dataRow of data) {
                const row = rowBuilder(dataRow);
                const idField = String(row[0]);
                const existing = idMap.get(idField);
                if (!existing) {
                    sheet.appendRow(row);
                    hasChanges = true;
                } else {
                    const currentData = existing.data;
                    let rowChanged = false;
                    if (currentData.length !== row.length) {
                        rowChanged = true;
                    } else {
                        for (let i = 0; i < row.length; i++) {
                            if (sheetName === 'PostInfo' && i === 4) continue;
                            const currentVal = normalizeValue(currentData[i]);
                            const newVal = normalizeValue(row[i]);
                            if (currentVal !== newVal) {
                                console.log(`${sheetName} ROW CHANGE DETECTED - Column ${i}: '${currentVal}' → '${newVal}'`);
                                rowChanged = true;
                                break;
                            }
                        }
                    }
                    if (rowChanged) {
                        batchUpdates.push({
                            range: sheet.getRange(existing.row, 1, 1, lastCol),
                            values: [row]
                        });
                        hasChanges = true;
                    }
                }
            }
            if (batchUpdates.length > 0) {
                for (const update of batchUpdates) {
                    update.range.setValues(update.values);
                }
            }
        }
        // hasChanges tracking removed - no caching
        return hasChanges;
    };
}

function getSheetData(sheetDoc, dataType) {
    const sheetNames = { threadData: 'ThreadInfo', accountData: 'AccountInfo' };
    return getSheetDataDirect(sheetDoc, sheetNames[dataType]);
}

function getAccountsForParent(sheetDoc, parentAccountId) {
    const accountData = getSheetData(sheetDoc, 'accountData');
    const editableAccounts = [];
    const excludedGroups = [14, ...TRACKER_CONFIG.groups.ooc, ...TRACKER_CONFIG.groups.archive];

    // Include the parent account itself (if not in excluded groups)
    if (accountData[parentAccountId] && !excludedGroups.includes(parseInt(accountData[parentAccountId].GroupID))) {
        editableAccounts.push(parentAccountId);
    }

    // Include all subaccounts where ParentID matches (excluding excluded groups)
    Object.values(accountData).forEach(account => {
        if (account.ParentID && parseInt(account.ParentID) === parentAccountId && !excludedGroups.includes(parseInt(account.GroupID))) {
            editableAccounts.push(parseInt(account.AccountID));
        }
    });

    return editableAccounts;
}

function getAllActiveAccounts(sheetDoc) {
    const accountData = getSheetData(sheetDoc, 'accountData');
    const editableAccounts = [];
    const excludedGroups = [14, ...TRACKER_CONFIG.groups.ooc, ...TRACKER_CONFIG.groups.archive];

    // Include all accounts that are not in excluded groups
    Object.values(accountData).forEach(account => {
        if (!excludedGroups.includes(parseInt(account.GroupID))) {
            editableAccounts.push(parseInt(account.AccountID));
        }
    });

    return editableAccounts;
}

function getAccountsForGroup(sheetDoc, groupId) {
    const accountData = getSheetData(sheetDoc, 'accountData');
    const editableAccounts = [];

    // Include all accounts that match the specified group
    Object.values(accountData).forEach(account => {
        if (parseInt(account.GroupID) === groupId) {
            editableAccounts.push(parseInt(account.AccountID));
        }
    });

    return editableAccounts;
}


const TRACKER_CONFIG = {
    forums: {
        ignore: [1, 2, 4, 5, 6, 8, 9, 29, 34, 37, 39, 40, 46, 47, 48, 49, 54, 55, 56, 57, 58, 61, 63, 64, 65, 66, 68, 70, 71, 72, 73, 74],
        ooc: [31, 30, 33, 32, 43, 44, 45],
        comms: [50, 51],
        archive: [38, 42]
    },
    groups: {
        ooc: [4, 6, 5],
        archive: [11]
    },
    threadTypes: {
        THREADS: "threads",
        COMMS: "comms",
        OOC: "ooc"
    },
    statuses: {
        NEW: "New",
        REPLIED: "Replied",
        COMPLETED: "Completed",
        ARCHIVED: "Archive"
    },
    threadSections: {
        threads: [
            { status: "New", title: "New Replies" },
            { status: "Untagged", title: "Untagged Topics" },
            { status: "Replied", title: "Active Topics" },
            { status: "Completed", title: "Completed Topics" },
            { status: "Archive", title: "Archived Topics" }
        ],
        comms: [
            { status: "New", title: "New Comms" },
            { status: "Untagged", title: "Untagged Comms" },
            { status: "Replied", title: "Active Comms" },
            { status: "Completed", title: "Completed Comms" },
            { status: "Archive", title: "Archived Comms" }
        ],
        ooc: [
            { status: "New", title: "New OOC" },
            { status: "Untagged", title: "Untagged OOC" },
            { status: "Replied", title: "Current OOC" },
            { status: "Completed", title: "Completed OOC" },
            { status: "Archive", title: "Archived OOC" }
        ]
    }
};

function doGet(e) {
    const sheetDoc = SpreadsheetApp.openById(SHEET_ID);
    SpreadsheetApp.setActiveSpreadsheet(sheetDoc);
    const worksheet = sheetDoc.getSheetByName("ThreadNotifs");

    const parentIdParam = e.parameter.parent_id;
    const trackerMode = e.parameter.tracker;
    const groupParam = e.parameter.group;
    const showChar = e.parameter.char;
    const viewMode = e.parameter.view || "replylist";
    const showCompleted = e.parameter.expandComplete || false;

    // Get accounts based on the request type
    let editableAccounts;
    console.log("parentIdParam received:", parentIdParam);
    console.log("trackerMode received:", trackerMode);
    console.log("groupParam received:", groupParam);

    if (trackerMode === "all") {
        console.log("Getting all active accounts");
        editableAccounts = getAllActiveAccounts(sheetDoc);
    } else if (groupParam) {
        console.log("Getting accounts for group:", groupParam);
        const groupId = parseInt(groupParam);
        editableAccounts = getAccountsForGroup(sheetDoc, groupId);
    } else if (parentIdParam) {
        console.log("Getting accounts for parent:", parentIdParam);
        const parentAccountId = parseInt(parentIdParam);
        editableAccounts = getAccountsForParent(sheetDoc, parentAccountId);
    } else {
        return ContentService.createTextOutput(JSON.stringify({ data: { characters: [], stats: {} }, error: "No parent account specified" }))
            .setMimeType(ContentService.MimeType.JSON);
    }
    console.log("editableAccounts found:", editableAccounts.length);

    if (editableAccounts.length === 0) {
        return ContentService.createTextOutput(JSON.stringify({ data: { characters: [], stats: {} }, error: "No accounts found" }))
            .setMimeType(ContentService.MimeType.JSON);
    }

    console.log('Loading ThreadNotifs from sheet');
    const lastRow = worksheet.getLastRow();
    const lastCol = worksheet.getLastColumn();
    const data = worksheet.getSheetValues(1, 1, lastRow, lastCol);
    const processedData = processTrackerData(data, editableAccounts, {
        trackerMode,
        showChar,
        viewMode,
        showCompleted
    }, sheetDoc);

    return ContentService.createTextOutput(JSON.stringify(processedData))
        .setMimeType(ContentService.MimeType.JSON);
}

function processTrackerData(data, editableAccounts, urlParams, sheetDoc) {
    const threadObject = getSheetData(sheetDoc, 'threadData');
    const accountObject = getSheetData(sheetDoc, 'accountData');
    const characterGroups = {};
    const statsCollector = {
        threads: { awaitingReply: [], activeCount: new Set(), untagged: [], newestWaiting: null, oldestWaiting: null },
        comms: { awaitingReply: [], activeCount: new Set(), untagged: [], newestWaiting: null, oldestWaiting: null },
        ooc: { awaitingReply: [], activeCount: new Set(), untagged: [], newestWaiting: null, oldestWaiting: null },
        totals: { threads: new Set(), chars: new Set(), comms: new Set(), ooc: new Set() }
    };
    const headers = data[0];
    for (let rowIndex = 1; rowIndex < data.length; rowIndex++) {
        const row = data[rowIndex];
        if (shouldSkipRowFast(row, headers, urlParams, editableAccounts)) continue;
        const entry = createEntryFromRow(row, headers);
        const charId = parseInt(entry.BaseID.split('_')[1]);
        if (threadObject[entry.ThreadID]) {
            entry.threadData = threadObject[entry.ThreadID];
        }
        if (accountObject[entry.PostByID]) {
            entry.PostByData = accountObject[entry.PostByID];
        }
        if (accountObject[entry.TaggedCharID]) {
            entry.TaggedCharData = accountObject[entry.TaggedCharID];
        }
        if (!entry.threadData || !entry.PostByData || !entry.TaggedCharData) {
            continue;
        }
        if (!characterGroups[charId]) {
            characterGroups[charId] = {
                id: charId,
                name: entry.TaggedCharData.AccountName || `Character ${charId}`,
                gid: entry.TaggedCharData.GroupID,
                hasEntries: false,
                canEdit: editableAccounts.includes(charId),
                threadTypes: {
                    threads: { statusGroups: {}, visible: false },
                    comms: { statusGroups: {}, visible: false },
                    ooc: { statusGroups: {}, visible: false }
                }
            };
        }
        const char = characterGroups[charId];
        char.hasEntries = true;
        const threadType = getThreadTypeServerSide(entry.ForumID);
        const status = entry.Status || 'New';
        const availableActions = {
            Skip: status === TRACKER_CONFIG.statuses.NEW,
            Close: [TRACKER_CONFIG.statuses.NEW, TRACKER_CONFIG.statuses.REPLIED].includes(status),
            Open: [TRACKER_CONFIG.statuses.REPLIED, TRACKER_CONFIG.statuses.COMPLETED, TRACKER_CONFIG.statuses.ARCHIVED].includes(status),
            Archive: [TRACKER_CONFIG.statuses.NEW, TRACKER_CONFIG.statuses.REPLIED, TRACKER_CONFIG.statuses.COMPLETED].includes(status)
        };
        const enhancedEntry = {
            ...entry,
            threadType: threadType,
            availableActions: availableActions,
            canEdit: editableAccounts.includes(charId),
            row: rowIndex
        };
        if (!char.threadTypes[threadType].statusGroups[status]) {
            const sectionConfig = TRACKER_CONFIG.threadSections[threadType];
            const statusConfig = sectionConfig.find(config => config.status === status);
            const title = statusConfig ? statusConfig.title : status;
            char.threadTypes[threadType].statusGroups[status] = {
                entries: [],
                isOpen: status !== TRACKER_CONFIG.statuses.COMPLETED || urlParams.showCompleted === "true",
                title: title
            };
        }
        char.threadTypes[threadType].statusGroups[status].entries.push(enhancedEntry);
        char.threadTypes[threadType].visible = true;
        const threadTypeKey = threadType === 'threads' ? 'threads' : threadType;
        statsCollector.totals[threadTypeKey].add(entry.ThreadID);
        statsCollector.totals.chars.add(charId);
        if (status === 'New') {
            statsCollector[threadType].awaitingReply.push(enhancedEntry);
            updateNewestOldestServerSide(statsCollector[threadType], enhancedEntry);
        } else if (status === 'Replied' && urlParams.viewMode !== "replylist") {
            statsCollector[threadType].activeCount.add(entry.ThreadID);
        } else if (status === 'Untagged') {
            statsCollector[threadType].untagged.push(enhancedEntry);
        }
    }
    const filteredChars = Object.values(characterGroups)
        .filter(char => char.name !== "TaggedCharName" && char.hasEntries)
        .sort((a, b) => {
            const nameA = (a.name || '').toUpperCase();
            const nameB = (b.name || '').toUpperCase();
            return nameA.localeCompare(nameB);
        });
    const finalStats = {
        chars: statsCollector.totals.chars.size,
        threads: statsCollector.totals.threads.size,
        comms: statsCollector.totals.comms.size,
        ooc: statsCollector.totals.ooc.size,
        waitingThreads: statsCollector.threads.awaitingReply.length,
        activeThreads: statsCollector.threads.activeCount.size,
        untaggedThreads: statsCollector.threads.untagged.length,
        waitingComms: statsCollector.comms.awaitingReply.length,
        activeComms: statsCollector.comms.activeCount.size,
        untaggedComms: statsCollector.comms.untagged.length,
        newestWaitingThread: statsCollector.threads.newestWaiting,
        oldestWaitingThread: statsCollector.threads.oldestWaiting,
        newestWaitingComm: statsCollector.comms.newestWaiting,
        oldestWaitingComm: statsCollector.comms.oldestWaiting
    };
    return {
        data: {
            characters: filteredChars,
            stats: finalStats
        }
    };
}

function shouldSkipRowFast(row, headers, urlParams, editableAccounts) {
    const baseIdIndex = headers.indexOf('BaseID');
    const forumIdIndex = headers.indexOf('ForumID');
    const postByGroupIndex = headers.indexOf('PostByGroup');
    const taggedCharIdIndex = headers.indexOf('TaggedCharID');
    if (row[baseIdIndex] === 'BaseID') return true;
    const baseId = row[baseIdIndex];
    if (!baseId) return true;
    const charId = parseInt(baseId.split('_')[1]);
    if (!editableAccounts.includes(charId)) return true;
    if (urlParams.trackerMode === "single" && row[taggedCharIdIndex] != urlParams.showChar) return true;
    const forumId = row[forumIdIndex] * 1;
    if (TRACKER_CONFIG.forums.ignore.includes(forumId)) return true;
    const postByGroup = row[postByGroupIndex] * 1;
    if (TRACKER_CONFIG.groups.ooc.includes(postByGroup)) return true;
    return false;
}
function createEntryFromRow(row, headers) {
    const entry = {};
    headers.forEach((header, index) => {
        entry[header] = row[index];
    });
    return entry;
}
function getThreadTypeServerSide(forumId) {
    if (TRACKER_CONFIG.forums.comms.includes(forumId)) return TRACKER_CONFIG.threadTypes.COMMS;
    if (forumId === 42) return TRACKER_CONFIG.threadTypes.COMMS;
    if (TRACKER_CONFIG.forums.ooc.includes(forumId)) return TRACKER_CONFIG.threadTypes.OOC;
    return TRACKER_CONFIG.threadTypes.THREADS;
}
function updateNewestOldestServerSide(typeStats, entry) {
    if (typeStats.newestWaiting == null || entry.PostID > typeStats.newestWaiting.PostID) {
        typeStats.newestWaiting = entry;
    }
    if (typeStats.oldestWaiting == null || entry.PostID < typeStats.oldestWaiting.PostID) {
        typeStats.oldestWaiting = entry;
    }
}
function normalizeValue(value) {
    return (value === null || value === undefined) ? "" : String(value).trim();
}

function loadAllSheetData(sheet) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();

    if (lastRow <= 1) {
        return { allData: [], lastRow, lastCol };
    }

    const allData = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    return { allData, lastRow, lastCol };
}

function getSheetDataDirect(sheetDoc, sheetName, processor = loadSheetInBatches) {
    console.log(`Loading ${sheetName} from sheet`);
    const worksheet = sheetDoc.getSheetByName(sheetName);
    return processor(worksheet);
}

function buildLookupMaps(allData, keyColumns) {
    const maps = keyColumns.map(() => new Map());

    for (let i = 1; i < allData.length; i++) {
        const rowData = allData[i];

        keyColumns.forEach((colIndex, mapIndex) => {
            const key = rowData[colIndex];
            if (key) {
                maps[mapIndex].set(String(key), { row: i + 1, data: rowData });
            }
        });
    }

    return maps;
}

function determineStatus(currentData, dataRow, proposedStatus) {
    const currentStatus = currentData[13];
    const currentPostId = currentData[2];

    if (currentStatus === TRACKER_CONFIG.statuses.ARCHIVED || currentStatus === TRACKER_CONFIG.statuses.COMPLETED) {
        return currentStatus;
    }

    if (currentPostId > dataRow.PostID) {
        return currentStatus;
    }

    if (dataRow.Archived) {
        return TRACKER_CONFIG.statuses.COMPLETED;
    }

    if (currentPostId === dataRow.PostID && currentStatus === TRACKER_CONFIG.statuses.REPLIED) {
        return currentStatus;
    }

    return proposedStatus;
}

function hasRowChanged(currentData, newRowData) {
    if (currentData.length !== newRowData.length) {
        return true;
    }
    for (let i = 0; i < newRowData.length; i++) {
        const currentVal = normalizeValue(currentData[i]);
        const newVal = normalizeValue(newRowData[i]);
        const isTimestamp = /\d{2}\.\d{2}\.\d{4} - \d{1,2}:\d{2} [AP]M/.test(currentVal) && /\d{2}\.\d{2}\.\d{4} - \d{1,2}:\d{2} [AP]M/.test(newVal);
        if (isTimestamp) {
            continue;
        }
        if (currentVal !== newVal) {
            console.log(`NOTIF ROW CHANGE DETECTED - Column ${i}: '${currentVal}' → '${newVal}'`);
            return true;
        }
    }
    return false;
}

function createReplierUpdate(existingReplier, dataRow, sheet) {
    if (!existingReplier) return null;
    const replyData = existingReplier.data;
    const replyPostId = replyData[2];
    const currentStatus = replyData[13];
    if (replyPostId < dataRow.PostID && !dataRow.Archived && currentStatus !== TRACKER_CONFIG.statuses.REPLIED) {
        return {
            range: sheet.getRange(existingReplier.row, 14),
            values: [[TRACKER_CONFIG.statuses.REPLIED]]
        };
    }
    return null;
}

function collectNotifUpdates(data, baseIdMap, replierIdMap, sheet, lastCol, headers) {
    const pendingUpdates = [];
    const newRows = [];
    let hasChanges = false;
    for (const dataRow of data) {
        const rowVals = objectToRowValues(sheet, dataRow, headers);
        const baseIdKey = String(dataRow.BaseID);
        const existingBase = baseIdMap.get(baseIdKey);
        if (!existingBase) {
            newRows.push(rowVals);
            hasChanges = true;
        } else {
            const currentData = existingBase.data;
            rowVals[13] = determineStatus(currentData, dataRow, rowVals[13]);
            if (hasRowChanged(currentData, rowVals)) {
                pendingUpdates.push({
                    range: sheet.getRange(existingBase.row, 1, 1, lastCol),
                    values: [rowVals]
                });
                hasChanges = true;
            }
        }
        const existingReplier = replierIdMap.get(String(dataRow.ReplierID));
        const replierUpdate = createReplierUpdate(existingReplier, dataRow, sheet);
        if (replierUpdate) {
            pendingUpdates.push(replierUpdate);
            hasChanges = true;
        }
    }
    return { pendingUpdates, newRows, hasChanges };
}

function updateNotifRow(sheetDoc, data) {
    const sheet = sheetDoc.getSheetByName("ThreadNotifs");
    let hasChanges = false;
    const { allData, lastRow, lastCol } = loadAllSheetData(sheet);
    if (allData.length === 0) {
        for (const dataRow of data) {
            const rowVals = objectToRowValues(sheet, dataRow);
            sheet.appendRow(rowVals);
            hasChanges = true;
        }
    } else {
        const headers = allData[0];
        const [baseIdMap, replierIdMap] = buildLookupMaps(allData, [0, 1]);
        const { pendingUpdates, newRows, hasChanges: updatesDetected } = collectNotifUpdates(
            data, baseIdMap, replierIdMap, sheet, lastCol, headers
        );
        hasChanges = hasChanges || updatesDetected;
        if (newRows.length > 0) {
            for (const row of newRows) {
                sheet.appendRow(row);
            }
        }
        if (pendingUpdates.length > 0) {
            for (const update of pendingUpdates) {
                update.range.setValues(update.values);
            }
        }
    }

    // No caching - hasChanges tracking removed

    return hasChanges;
}

function objectToRowValues(sheet, r, headers = null) {
    const h = headers || sheet.getSheetValues(1, 1, 1, sheet.getLastColumn())[0];

    return h.map(field => r[field] || "");
};