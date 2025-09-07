const SPREADSHEET_ID = '1FmA7SHc7wtxL3y8VTtczt1jADSfuJ4c9GzyDfOcxpnE';

// Helper function to parse POST data (form-encoded or JSON)
function parsePostData(postData) {
  if (!postData || !postData.contents) {
    return {};
  }

  try {
    // Try JSON first
    return JSON.parse(postData.contents);
  } catch (e) {
    // If JSON fails, parse as form-encoded
    const formData = postData.contents;
    const params = new URLSearchParams(formData);
    const result = {};
    for (const [key, value] of params.entries()) {
      result[key] = value;
    }
    return result;
  }
}

// ===================================
// MAIN HANDLERS
// ===================================

function doGet(e) {
  try {
    const params = e.parameter;
    console.log('doGet called with:', params);

    const clean = (str) => str ? str.trim() : '';
    const action = clean(params.action);
    const id = clean(params.id);
    const companyName = clean(params.companyName);
    const firstName = clean(params.firstName);
    const lastName = clean(params.lastName);
    const middleName = clean(params.middleName);

    if (action === 'getProfile') {
      return getProfileById(id, companyName);
    } else if (action === 'getProfileByFullName') {
      return getProfileByFullName(firstName, lastName, middleName, companyName);
    } else {
      return createJsonResponse({ success: false, message: 'Invalid or missing action.' });
    }
  } catch (error) {
    console.error('Error in doGet:', error);
    sendErrorAlert('doGet', error);
    return createJsonResponse({
      success: false,
      message: 'Server error processing request.',
      error: error.message
    });
  }
}

function doPost(e) {
  try {
    console.log('doPost called with data:', e.postData?.contents);
    const payload = parsePostData(e.postData);
    console.log('Parsed payload:', payload);

    if (payload.action === 'updateProfile') {
      return updateProfile(payload);
    } else if (payload.action === 'createProfile') {
      return createProfile(payload);
    } else if (payload.action === 'saveTransaction') {
      return saveTransaction(payload);
    } else if (payload.action === 'getProfile') {
      return getProfileById(payload.id, payload.companyName);
    } else if (payload.action === 'getProfileByFullName') {
      return getProfileByFullName(payload.firstName, payload.lastName, payload.middleName, payload.companyName);
    } else {
      console.log('Invalid POST action:', payload.action);
      return createJsonResponse({
        success: false,
        message: 'Invalid POST action specified.'
      });
    }
  } catch (error) {
    console.error('Error in doPost:', error);
    sendErrorAlert('doPost', error);
    return createJsonResponse({
      success: false,
      message: 'Server error in doPost.',
      error: error.message
    });
  }
}

// ===================================
// SEARCH FUNCTIONS (FAST WITH HASH MAP)
// ===================================

function getProfileById(id, companyName) {
  try {
    console.time('getProfileById');
    console.log('Searching profile by ID:', id, 'Company:', companyName);

    if (!id) {
      return createJsonResponse({ success: false, message: 'ID is required.' });
    }

  const { idMap, meta } = buildHashMap();
  const norm = s => (s || '').toString().trim().toLowerCase();
  let profile = idMap[norm(id)];

    if (!profile) {
      return createJsonResponse({ success: false, message: `Profile with ID ${id} not found.` });
    }

    // If we have a lightweight cache, we might need to fetch full profile data from the sheet
    if (meta && meta.lightweight && profile.sheetName) {
      try {
        console.log('Fetching full profile data from sheet for lightweight cache...');
        const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(profile.sheetName);
        if (sheet) {
          const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
          const dataRows = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
          
          // Find the full profile data
          for (const row of dataRows) {
            if (norm(row[0]) === norm(id)) {
              const fullProfile = { sheetName: profile.sheetName };
              for (let j = 0; j < headers.length; j++) {
                const key = toCamelCase(headers[j]);
                const value = row[j] === '' || row[j] === null ? '' : row[j];
                fullProfile[key] = value;
              }
              profile = fullProfile;
              break;
            }
          }
        }
      } catch (sheetError) {
        console.warn('Could not fetch full profile from sheet, using lightweight data:', sheetError.message);
      }
    }

    // If a company is provided, normalize it to a sheet name and ensure it matches
    if (companyName) {
      const normalizedSheet = mapCompanyToSheetFromName(companyName) || companyName;
      const allowedSheets = ['Company1','Company2','Company3','Company4','Company5','Company6','Company7','Others'];
      const expectedSheet = allowedSheets.includes(normalizedSheet) ? normalizedSheet : null;
      if (expectedSheet && profile.sheetName !== expectedSheet) {
        return createJsonResponse({
          success: false,
          message: `ID ${id} does not belong to ${companyName}.`
        });
      }
    }

  console.timeEnd('getProfileById');
  return createJsonResponse({ success: true, profile, profiles: [profile], ...profile });
  } catch (error) {
    console.error('Error in getProfileById:', error);
    sendErrorAlert('getProfileById', error);
    return createJsonResponse({
      success: false,
      message: 'Server error while fetching profile.',
      error: error.message
    });
  }
}

function getProfileByFullName(firstName, lastName, middleName, companyName) {
  try {
    console.time('getProfileByFullName');
    console.log('Searching by name:', { firstName, lastName, middleName, companyName });

    if (!firstName || !lastName) {
      return createJsonResponse({
        success: false,
        message: 'First Name and Last Name are required.'
      });
    }

    // Map company name to correct sheet
    const sheetName = mapCompanyToSheetFromName(companyName);
    if (!sheetName) {
      return createJsonResponse({
        success: false,
        message: 'Invalid or unsupported company name.'
      });
    }
    // Try fast lookup using cached hash maps
    const { nameMap, partialNameMap, meta } = buildHashMap();
    const norm = s => (s || '').toString().trim().toLowerCase();
    const keyFull = `${norm(firstName)}_${norm(lastName)}_${norm(middleName)}`;
    const keyPartial = `${norm(firstName)}_${norm(lastName)}`;

    let candidates = [];
    if (nameMap && nameMap[keyFull]) candidates = nameMap[keyFull].slice();
    if (candidates.length === 0 && partialNameMap && partialNameMap[keyPartial]) candidates = partialNameMap[keyPartial].slice();

    if (candidates.length > 0) {
      const filtered = candidates.filter(p => p.sheetName === sheetName);
      if (filtered.length > 0) {
        // If we have lightweight cache, we should use the sheet scan approach to get full data
        // rather than returning incomplete cached profile data
        if (meta && meta.lightweight) {
          console.log('Lightweight cache detected, falling back to sheet scan for complete data...');
        } else {
          console.timeEnd('getProfileByFullName');
          return createJsonResponse({ success: true, profiles: filtered });
        }
      }
    }

    // Fallback to scanning the sheet if cache lookup fails
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      return createJsonResponse({
        success: false,
        message: `Sheet "${sheetName}" not found.`
      });
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return createJsonResponse({
        success: false,
        message: 'No data found in sheet.'
      });
    }

    const dataRange = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());
    const dataRows = dataRange.getValues();

    // Determine indices using normalized headers and synonyms, with fallback to A/B/C
    const headerIndexByNorm = {};
    for (let i = 0; i < headers.length; i++) {
      const h = (headers[i] || '').toString().trim().toLowerCase().replace(/\s+/g, '');
      if (h) headerIndexByNorm[h] = i;
    }

    function findIdx(candidates, fallbackIndex) {
      for (const c of candidates) {
        const key = c.replace(/\s+/g, '').toLowerCase();
        if (headerIndexByNorm.hasOwnProperty(key)) return headerIndexByNorm[key];
      }
      return fallbackIndex;
    }

  const idxLast = findIdx(['Last Name', 'Lastname', 'Surname', 'Family Name'], 1);
  const idxFirst = findIdx(['First Name', 'Firstname', 'Given Name', 'GivenName'], 2);
  const idxMiddle = findIdx(['Middle Name', 'Middlename', 'Middle Initial', 'MI'], 3);

  const firstNorm = norm(firstName);
  const lastNorm = norm(lastName);
  const middleNorm = norm(middleName);

    const matches = [];
  for (const row of dataRows) {
      const rowFirstName = norm(row[idxFirst]);
      const rowLastName = norm(row[idxLast]);
      const rowMiddleName = idxMiddle !== -1 ? norm(row[idxMiddle]) : '';

      const nameMatch = rowFirstName.includes(firstNorm) && rowLastName.includes(lastNorm) &&
        (!middleName || rowMiddleName.includes(middleNorm));

      if (nameMatch) {
        const profile = { success: true };
        for (let j = 0; j < headers.length; j++) {
          const key = toCamelCase(headers[j]);
          profile[key] = row[j] == null ? '' : row[j];
        }
        profile.sheetName = sheetName;
        matches.push(profile);
      }
    }

    console.timeEnd('getProfileByFullName');

    if (matches.length > 0) {
      return createJsonResponse({ success: true, profiles: matches });
    } else {
      return createJsonResponse({
        success: false,
        message: `No profiles found for ${firstName} ${lastName} in ${companyName}.`
      });
    }

  } catch (error) {
    console.error('Error in getProfileByFullName:', error);
    sendErrorAlert('getProfileByFullName', error);
    return createJsonResponse({
      success: false,
      message: 'Server error during name search.',
      error: error.message
    });
  }
}

// Helper: Map company full name to actual sheet name
function mapCompanyToSheetFromName(companyName) {
  if (!companyName) return null;
  const c = companyName.toString().trim().toLowerCase();
  
  // Accept exact sheet codes
  const direct = {
    'company1': 'Company1',
    'company2': 'Company2',
    'company3': 'Company3',
    'company4': 'Company4',
    'company5': 'Company5',
    'company6': 'Company6',
  'company7': 'Company7',
  'company8': 'Company8',
  'company9': 'Company9',
  'company10': 'Company10',
  'company11': 'Company11',
    'others': 'Others',
    'other': 'Others'
  };
  if (direct[c]) return direct[c];
  // Only accept canonical Company1..Company11; map unrecognized to Others
  if (c === 'company1') return 'Company1';
  if (c === 'company2') return 'Company2';
  if (c === 'company3') return 'Company3';
  if (c === 'company4') return 'Company4';
  if (c === 'company5') return 'Company5';
  if (c === 'company6') return 'Company6';
  if (c === 'company7') return 'Company7';
  if (c === 'company8') return 'Company8';
  if (c === 'company9') return 'Company9';
  if (c === 'company10') return 'Company10';
  if (c === 'company11') return 'Company11';
  if (c === 'other' || c === 'others') return 'Others';

  console.log(`Backend: Unmapped company "${companyName}" will be saved to Others sheet`);
  return 'Others';
}

// ===================================
// HASH MAP & CACHE
// ===================================

function buildHashMap() {
  const CACHE_KEY = 'profile_hash_map_v2';
  const TTL_SECONDS = 300; // 5 minutes

  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEY);
  if (cached) {
    console.log('Loading profile data from cache...');
    const parsedCache = JSON.parse(cached);
    
    // Check if this is a lightweight cache that needs full profile data fetching
    if (parsedCache.meta && parsedCache.meta.lightweight) {
      console.log('Lightweight cache detected. Using for basic lookups, but full data may require sheet access.');
    }
    
    return parsedCache;
  }

  console.log('Cache miss. Building hash map from spreadsheet...');
  const lock = LockService.getScriptLock();
  const gotLock = lock.tryLock(10000);
  if (!gotLock) {
    // Another process is probably building the cache; try to read it again
    const retry = cache.get(CACHE_KEY);
    if (retry) return JSON.parse(retry);
    // If still not available, proceed without lock to avoid blocking indefinitely
    console.warn('Could not obtain lock for cache build; proceeding without exclusive lock.');
  }

  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheets = spreadsheet.getSheets();
    const idMap = {};
    const nameMap = {};
    const partialNameMap = {};

    const normalize = (str) => (str || '').toString().trim().toLowerCase();

    for (const sheet of sheets) {
      const sheetName = sheet.getName();
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) continue;

      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const dataRows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();

      for (const row of dataRows) {
        const id = normalize(row[0]);

        const profile = { sheetName };
        let firstName = '', lastName = '', middleName = '';

        for (let j = 0; j < headers.length; j++) {
          const key = toCamelCase(headers[j]);
          const value = row[j] === '' || row[j] === null ? '' : row[j];
          profile[key] = value;

          if (key === 'firstName') firstName = value;
          if (key === 'lastName') lastName = value;
          if (key === 'middleName') middleName = value;
        }

        if (id) {
          profile.id = id;
          idMap[id] = profile;
        }

        const fullNameKey = `${normalize(firstName)}_${normalize(lastName)}_${normalize(middleName)}`;
        if (fullNameKey.trim() !== '__' && fullNameKey.trim() !== '_' ) {
          if (!nameMap[fullNameKey]) nameMap[fullNameKey] = [];
          nameMap[fullNameKey].push(profile);
        }

        const partialKey = `${normalize(firstName)}_${normalize(lastName)}`;
        if (partialKey.trim() !== '_' ) {
          if (!partialNameMap[partialKey]) partialNameMap[partialKey] = [];
          partialNameMap[partialKey].push(profile);
        }
      }
    }

    const resultMap = { idMap, nameMap, partialNameMap };
    
    // Try to cache, but handle "argument too large" gracefully
    try {
      const serialized = JSON.stringify(resultMap);
      const sizeInKB = Math.round(serialized.length / 1024);
      console.log(`Hash map size: ${sizeInKB}KB`);
      
      if (sizeInKB > 80) {
        // Too large for cache - create a lighter version with just essential data
        console.warn(`Cache data too large (${sizeInKB}KB), creating lightweight version...`);
        
        const lightMap = {
          idMap: {},
          nameMap: {},
          partialNameMap: {},
          meta: { totalProfiles: Object.keys(idMap).length, lightweight: true }
        };
        
        // Only cache essential fields for each profile to reduce size
        for (const [key, profile] of Object.entries(idMap)) {
          lightMap.idMap[key] = {
            id: profile.id,
            firstName: profile.firstName || '',
            lastName: profile.lastName || '',
            middleName: profile.middleName || '',
            sheetName: profile.sheetName
          };
        }
        
        // For name maps, just store references to reduce duplication
        for (const [nameKey, profiles] of Object.entries(nameMap)) {
          lightMap.nameMap[nameKey] = profiles.map(p => ({
            id: p.id,
            firstName: p.firstName || '',
            lastName: p.lastName || '',
            middleName: p.middleName || '',
            sheetName: p.sheetName
          }));
        }
        
        for (const [partialKey, profiles] of Object.entries(partialNameMap)) {
          lightMap.partialNameMap[partialKey] = profiles.map(p => ({
            id: p.id,
            firstName: p.firstName || '',
            lastName: p.lastName || '',
            middleName: p.middleName || '',
            sheetName: p.sheetName
          }));
        }
        
        const lightSerialized = JSON.stringify(lightMap);
        const lightSizeInKB = Math.round(lightSerialized.length / 1024);
        console.log(`Lightweight cache size: ${lightSizeInKB}KB`);
        
        if (lightSizeInKB <= 90) {
          cache.put(CACHE_KEY, lightSerialized, TTL_SECONDS);
          console.log(`Lightweight hash map cached successfully: ${Object.keys(idMap).length} profiles.`);
        } else {
          console.warn(`Even lightweight cache too large (${lightSizeInKB}KB), skipping cache.`);
        }
      } else {
        cache.put(CACHE_KEY, serialized, TTL_SECONDS);
        console.log(`Hash map cached successfully: ${Object.keys(idMap).length} profiles.`);
      }
    } catch (cacheError) {
      console.error('Failed to cache hash map:', cacheError.message);
      console.log('Continuing without cache...');
    }
    
    return resultMap;
  } finally {
    try { lock.releaseLock(); } catch (e) { /* ignore */ }
  }
}

// ===================================
// PROFILE MANAGEMENT
// ===================================

function updateProfile(payload) {
  try {
    console.log('Updating profile:', payload);
    const { idNumber, companyName, updates, match } = payload;

    // Determine target sheet more flexibly:
    // - If client sent a sheet code or long company name, map it.
    // - If still unknown and idNumber exists, try resolving via cache entry for that ID.
    let sheetName = mapCompanyToSheetFromName(companyName) || companyName || '';
    if (!sheetName && idNumber) {
      const { idMap } = buildHashMap();
      const norm = s => (s || '').toString().trim().toLowerCase();
      const p = idMap[norm(idNumber)];
      if (p && p.sheetName) sheetName = p.sheetName;
    }
    if (!sheetName) {
      return createJsonResponse({ 
        success: false, 
        message: `No valid sheet found for company ${companyName} and ID ${idNumber || '(none)'}.`
      });
    }

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
    if (!sheet) {
      return createJsonResponse({ 
        success: false, 
        message: `Sheet ${sheetName} not found.`
      });
    }

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const dataRows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];

    // Build header index map with synonyms and fallback indices (A: ID, B: Last, C: First, D: Middle)
    const headerIndexByNorm = {};
    for (let i = 0; i < headers.length; i++) {
      const h = (headers[i] || '').toString().trim().toLowerCase().replace(/\s+/g, '');
      if (h) headerIndexByNorm[h] = i;
    }
    function findIdx(candidates, fallbackIndex) {
      for (const c of candidates) {
        const key = c.replace(/\s+/g, '').toLowerCase();
        if (headerIndexByNorm.hasOwnProperty(key)) return headerIndexByNorm[key];
      }
      return fallbackIndex;
    }
    const idxId = 0;
    const idxLast = findIdx(['Last Name','Lastname','Surname','Family Name'], 1);
    const idxFirst = findIdx(['First Name','Firstname','Given Name','GivenName'], 2);
    const idxMiddle = findIdx(['Middle Name','Middlename','Middle Initial','MI'], 3);
    const idxSuffix = findIdx(['Suffix'], headers.indexOf('Suffix'));

    // Helper to apply updates to the given row number (1-based in sheet)
    function applyUpdates(rowToUpdate) {
      for (const key in updates) {
        let columnName;
        switch (key) {
          case 'lastName': columnName = 'Last Name'; break;
          case 'firstName': columnName = 'First Name'; break;
          case 'middleName': columnName = 'Middle Name'; break;
          case 'suffix': columnName = 'Suffix'; break;
          case 'birthdate': columnName = 'Birthdate'; break;
          case 'gender': columnName = 'Gender'; break;
          case 'contactNumber': columnName = 'Contact Number'; break;
          case 'emailAddress': columnName = 'Email Address'; break;
          case 'civilStatus': columnName = 'Civil Status'; break;
          case 'companyDepartment': columnName = 'Company Department'; break;
          default: columnName = null;
        }
        if (columnName) {
          const colIndex = headers.indexOf(columnName);
          if (colIndex !== -1) {
            sheet.getRange(rowToUpdate, colIndex + 1).setValue(updates[key]);
          }
        }
      }
    }

    const norm = s => (s || '').toString().trim().toLowerCase();
    // 1) Try by ID if provided
    if (idNumber) {
      for (let i = 0; i < dataRows.length; i++) {
        if (norm(dataRows[i][idxId]) === norm(idNumber)) {
          applyUpdates(i + 2);
          clearCache();
          return createJsonResponse({ success: true, message: 'Profile updated successfully.' });
        }
      }
      // If ID provided but not found, continue to name-based match as fallback
    }

    // 2) Name-based match: prefer original names from payload.match if available
    const m = match || {};
    const targetLast = norm(m.lastName);
    const targetFirst = norm(m.firstName);
    const targetMiddle = norm(m.middleName);
    const targetSuffix = norm(m.suffix);

    let matchedIndex = -1;
    if (targetLast || targetFirst) {
      for (let i = 0; i < dataRows.length; i++) {
        const rowLast = norm(dataRows[i][idxLast]);
        const rowFirst = norm(dataRows[i][idxFirst]);
        const rowMiddle = idxMiddle !== -1 ? norm(dataRows[i][idxMiddle]) : '';
        const rowSuffix = idxSuffix !== -1 ? norm(dataRows[i][idxSuffix]) : '';
        const ok = rowLast === targetLast && rowFirst === targetFirst && rowMiddle === targetMiddle && (!targetSuffix || rowSuffix === targetSuffix);
        if (ok) { matchedIndex = i; break; }
      }
    }

    // 3) If still not found, try using the prospective current names (after update) by merging match + updates
    if (matchedIndex === -1) {
      const merged = {
        lastName: m.lastName || updates.lastName,
        firstName: m.firstName || updates.firstName,
        middleName: m.middleName || updates.middleName,
        suffix: m.suffix || updates.suffix
      };
      const tLast = norm(merged.lastName);
      const tFirst = norm(merged.firstName);
      const tMiddle = norm(merged.middleName);
      const tSuffix = norm(merged.suffix);
      if (tLast || tFirst) {
        for (let i = 0; i < dataRows.length; i++) {
          const rowLast = norm(dataRows[i][idxLast]);
          const rowFirst = norm(dataRows[i][idxFirst]);
          const rowMiddle = idxMiddle !== -1 ? norm(dataRows[i][idxMiddle]) : '';
          const rowSuffix = idxSuffix !== -1 ? norm(dataRows[i][idxSuffix]) : '';
          const ok = rowLast === tLast && rowFirst === tFirst && rowMiddle === tMiddle && (!tSuffix || rowSuffix === tSuffix);
          if (ok) { matchedIndex = i; break; }
        }
      }
    }

    if (matchedIndex !== -1) {
      applyUpdates(matchedIndex + 2);
      clearCache();
      return createJsonResponse({ success: true, message: 'Profile updated successfully.' });
    }

    return createJsonResponse({ success: false, message: `Could not locate profile to update in ${sheetName}.` });
  } catch (error) {
    console.error('Error in updateProfile:', error);
    sendErrorAlert('updateProfile', error);
    return createJsonResponse({ success: false, message: 'Error updating profile: ' + error.message });
  }
}

function createProfile(payload) {
  try {
    console.log('Creating profile:', payload);
    const sheetName = payload.companyName;
    if (!sheetName) {
      return createJsonResponse({ success: false, message: 'No company selected.' });
    }

    // Use a script lock to avoid race conditions that can cause duplicates
    const lock = LockService.getScriptLock();
    try { lock.waitLock(20000); } catch (e) { console.warn('createProfile: could not obtain lock in time, proceeding cautiously.', e); }

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
    if (!sheet) {
      return createJsonResponse({ success: false, message: `Sheet ${sheetName} not found.` });
    }
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const dataRows = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];

    const norm = (s) => (s || '').toString().trim().toLowerCase();
    // header index helper with synonyms and fallbacks
    const headerIndexByNorm = {};
    for (let i = 0; i < headers.length; i++) {
      const h = (headers[i] || '').toString().trim().toLowerCase().replace(/\s+/g, '');
      if (h) headerIndexByNorm[h] = i;
    }
    function findIdx(candidates, fallbackIndex) {
      for (const c of candidates) {
        const key = c.replace(/\s+/g, '').toLowerCase();
        if (headerIndexByNorm.hasOwnProperty(key)) return headerIndexByNorm[key];
      }
      return fallbackIndex;
    }
    const idxId = 0; // Column A by template
    const idxLast = findIdx(['Last Name', 'Lastname', 'Surname', 'Family Name'], 1);
    const idxFirst = findIdx(['First Name', 'Firstname', 'Given Name', 'GivenName'], 2);
    const idxMiddle = findIdx(['Middle Name', 'Middlename', 'Middle Initial', 'MI'], 3);

    const newId = norm(payload.idNumber);
    const newLast = norm(payload.lastName);
    const newFirst = norm(payload.firstName);
    const newMiddle = norm(payload.middleName);

    // Check duplicates by ID if provided
    if (newId) {
      for (const row of dataRows) {
        if (norm(row[idxId]) === newId) {
          try { lock.releaseLock(); } catch (e) {}
          return createJsonResponse({ success: false, message: `ID ${payload.idNumber} already exists.` });
        }
      }
    }

    // Check duplicates by full name (case-insensitive), even if ID is provided
    if (newLast || newFirst) {
      for (const row of dataRows) {
        const rowLast = norm(row[idxLast]);
        const rowFirst = norm(row[idxFirst]);
        const rowMiddle = idxMiddle !== -1 ? norm(row[idxMiddle]) : '';
        const nameMatch = rowLast === newLast && rowFirst === newFirst && rowMiddle === newMiddle;
        if (nameMatch) {
          try { lock.releaseLock(); } catch (e) {}
          return createJsonResponse({ success: false, message: `A profile for ${payload.firstName} ${payload.lastName} already exists in ${sheetName}.` });
        }
      }
    }

    const newRow = [
      payload.idNumber || '',
      payload.lastName || '',
      payload.firstName || '',
      payload.middleName || '',
      payload.suffix || '',
      payload.birthdate || '',
      payload.gender || '',
      payload.contactNumber || '',
      payload.emailAddress || '',
      payload.civilStatus || '',
      payload.companyDepartment || ''
    ];

    sheet.appendRow(newRow);
    clearCache(); // New profile → refresh cache
    try { lock.releaseLock(); } catch (e) {}
    return createJsonResponse({ success: true, message: 'Profile created successfully.' });
  } catch (error) {
    console.error('Error in createProfile:', error);
    sendErrorAlert('createProfile', error);
    return createJsonResponse({ success: false, message: 'Error creating profile: ' + error.message });
  }
}

function saveTransaction(payload) {
  try {
    console.log('Saving transaction:', payload);
    return createJsonResponse({ success: true, message: 'Transaction saved successfully.' });
  } catch (error) {
    console.error('Error in saveTransaction:', error);
    sendErrorAlert('saveTransaction', error);
    return createJsonResponse({ success: false, message: 'Error saving transaction: ' + error.message });
  }
}

// ===================================
// HELPERS
// ===================================

function getSheetForId(id, companyName) {
  try {
    const idString = id.toString();
    const idCompany1Prefix = idString.substring(0, 3);
    const idCompany3Prefix = idString.substring(0, 2);
    const idCompany4to7Prefix = idString.substring(0, 4);

    const validCompany1Prefixes = ['600', '601', '602', '603', '604', '605', '606', '607', '608', '609'];
    const validCompany3Prefixes = ['F1', 'F2'];
    const validCompany4Prefixes = ['1000'];
    const validCompany5Prefixes = ['4000'];
    const validCompany6Prefixes = ['6000'];
    const validCompany7Prefixes = ['6800'];

    if (companyName === 'Company1' && idString.length === 7 && validCompany1Prefixes.includes(idCompany1Prefix)) {
      return 'Company1';
    } else if (companyName === 'Company3' && idString.length === 8 && validCompany3Prefixes.includes(idCompany3Prefix)) {
      return 'Company3';
    } else if (companyName === 'Company4' && idString.length === 8 && validCompany4Prefixes.includes(idCompany4to7Prefix)) {
      return 'Company4';
    } else if (companyName === 'Company5' && idString.length === 8 && validCompany5Prefixes.includes(idCompany4to7Prefix)) {
      return 'Company5';
    } else if (companyName === 'Company6' && idString.length === 8 && validCompany6Prefixes.includes(idCompany4to7Prefix)) {
      return 'Company6';
    } else if (companyName === 'Company7' && idString.length === 8 && validCompany7Prefixes.includes(idCompany4to7Prefix)) {
      return 'Company7';
    }
    return null;
  } catch (error) {
    console.error('Error in getSheetForId:', error);
    return null;
  }
}

function toCamelCase(str) {
  if (!str) return '';
  return str.trim().split(' ').map((word, index) => {
    if (index === 0) return word.toLowerCase();
    return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
  }).join('');
}

function mapCompanyToSheet(companyName) {
  const map = {
    'Company1': 'Company1',
    'Company3': 'Company3',
    'Company4': 'Company4',
    'Company5': 'Company5',
    'Company6': 'Company6',
    'Company7': 'Company7'
  };
  return map[companyName] || null;
}

function createJsonResponse(dataObject) {
  return ContentService.createTextOutput(JSON.stringify(dataObject))
      .setMimeType(ContentService.MimeType.JSON);
}

function sendErrorAlert(functionName, error) {
  const ADMIN_EMAIL = 'IT@multilifecare.ph'; // ⚠️ CHANGE THIS
  const subject = `[Google Apps Script Alert] Error in ${functionName}`;
  const body = `
    An error occurred in Google Apps Script function: ${functionName}
    
    Message: ${error.message}
    Stack: ${error.stack || 'No stack trace'}
    Time: ${new Date().toString()}
    
    Please check the logs in Apps Script dashboard.
  `;

  try {
    const lock = LockService.getScriptLock();
    if (lock.tryLock(10000)) {
      const lastAlert = PropertiesService.getScriptProperties().getProperty('lastErrorAlert');
      const now = new Date().getTime();
      if (!lastAlert || now - parseInt(lastAlert) > 15 * 60 * 1000) {
        MailApp.sendEmail(ADMIN_EMAIL, subject, body);
        PropertiesService.getScriptProperties().setProperty('lastErrorAlert', now.toString());
      }
      lock.releaseLock();
    }
  } catch (e) {
    console.error('Failed to send alert:', e);
  }
}

function clearCache() {
  try {
    CacheService.getScriptCache().remove('profile_hash_map_v2');
    console.log('Script cache cleared after update/create.');
  } catch (e) {
    console.warn('Failed to clear script cache, falling back to user cache.', e);
    try { CacheService.getUserCache().remove('profile_hash_map_v2'); } catch (er) { /* ignore */ }
  }
}