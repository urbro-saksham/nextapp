import { NextRequest, NextResponse } from 'next/server';

export async function POST(req: NextRequest) {
  try {
    const data = await req.json();

    const tenantId = process.env.MS_TENANT_ID;
    const clientId = process.env.MS_CLIENT_ID;
    const clientSecret = process.env.MS_CLIENT_SECRET;
    const siteName = process.env.SHAREPOINT_SITE_NAME || 'lumzy';
    const filePath = process.env.SHAREPOINT_FILE_PATH || 'HR Data/Emp Data.xlsx';

    if (!tenantId || !clientId || !clientSecret) {
      console.error('Missing MS Entra credentials in environment variables.');
      return NextResponse.json(
        { error: 'Server configuration error: Missing API credentials.' },
        { status: 500 }
      );
    }

    // 1. Get OAuth Access Token from Microsoft Entra ID (Azure)
    console.log('Acquiring Microsoft Graph API access token...');
    const tokenUrl = `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`;
    const tokenBody = new URLSearchParams({
      grant_type: 'client_credentials',
      client_id: clientId,
      client_secret: clientSecret,
      scope: 'https://graph.microsoft.com/.default',
    });

    const tokenResponse = await fetch(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: tokenBody.toString(),
    });

    if (!tokenResponse.ok) {
      const errText = await tokenResponse.text();
      console.error('Failed to acquire token:', errText);
      return NextResponse.json(
        { error: 'Authentication with Microsoft Graph failed.' },
        { status: 500 }
      );
    }

    const { access_token: token } = await tokenResponse.json();

    // Helper fetch with Authorization header
    const graphFetch = async (url: string, options: RequestInit = {}) => {
      const res = await fetch(url, {
        ...options,
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json',
          ...options.headers,
        },
      });
      if (!res.ok) {
        const text = await res.text();
        throw new Error(`Graph API Error (${res.status}) on ${url}: ${text}`);
      }
      return res.json();
    };

    // 2. Find SharePoint Site ID
    console.log(`Resolving SharePoint site ID for site name: "${siteName}"...`);
    let siteId = '';
    
    // Guess hostnames based on siteName
    const configuredHostname = process.env.MS_SHAREPOINT_HOSTNAME;
    const guessHostname = `${siteName}.sharepoint.com`;
    const fallbackHostnames = Array.from(new Set([configuredHostname, guessHostname, 'lumzy.sharepoint.com'].filter(Boolean) as string[]));

    // Collect direct URLs to attempt first (highly reliable and avoids 401 generalException on search)
    const directUrls: string[] = [];
    for (const host of fallbackHostnames) {
      // Subsite path
      directUrls.push(`https://graph.microsoft.com/v1.0/sites/${host}:/sites/${siteName}`);
      // Root site path
      directUrls.push(`https://graph.microsoft.com/v1.0/sites/${host}`);
    }
    // Also try standard tenant root site path
    directUrls.push('https://graph.microsoft.com/v1.0/sites/root');

    let lastError: any = null;
    for (const url of directUrls) {
      try {
        console.log(`Attempting direct site resolution: ${url}`);
        const result = await graphFetch(url);
        if (result && result.id) {
          siteId = result.id;
          console.log(`Site ID resolved via direct path: ${siteId}`);
          break;
        }
      } catch (err: any) {
        console.warn(`Direct site resolution failed for ${url}:`, err.message);
        lastError = err;
      }
    }

    // Fallback: If all direct paths failed, try search as a last resort
    if (!siteId) {
      try {
        console.log(`Falling back to search query for site "${siteName}"...`);
        const searchUrl = `https://graph.microsoft.com/v1.0/sites?search=${encodeURIComponent(siteName)}`;
        const searchResult = await graphFetch(searchUrl);
        if (searchResult.value && searchResult.value.length > 0) {
          siteId = searchResult.value[0].id;
          console.log(`Site ID resolved via search query fallback: ${siteId}`);
        }
      } catch (searchErr: any) {
        console.error('Search query fallback failed:', searchErr.message);
        if (!lastError) lastError = searchErr;
      }
    }

    if (!siteId) {
      return NextResponse.json(
        { error: `Could not find SharePoint site "${siteName}". Please ensure admin consent has been granted for "Sites.Read.All" in Entra ID and check your SHAREPOINT_SITE_NAME in .env.local. Error details: ${lastError?.message || 'Unknown'}` },
        { status: 400 }
      );
    }

    console.log(`Site ID resolved successfully: ${siteId}`);

    // 3. Resolve the Excel file metadata directly via its path (highly reliable, no search pollution)
    let driveItemResolved = false;
    let resolvedPath = filePath;
    let itemId = '';
    
    const pathAttempts = Array.from(new Set([
      filePath,                                    // e.g. "Shared Documents/HR Data/Emp Data.xlsx"
      filePath.replace(/^Shared Documents\//i, ''), // e.g. "HR Data/Emp Data.xlsx"
      filePath.replace(/^Documents\//i, '')         // e.g. "HR Data/Emp Data.xlsx"
    ].filter(Boolean)));

    let fileResolveError: any = null;
    for (const attempt of pathAttempts) {
      const tempEncoded = attempt
        .split('/')
        .map(encodeURIComponent)
        .join('/');
      const testUrl = `https://graph.microsoft.com/v1.0/sites/${siteId}/drive/root:/${tempEncoded}`;
      try {
        console.log(`Locating Excel file directly at path: "${attempt}"...`);
        const result = await graphFetch(testUrl);
        if (result && result.id) {
          itemId = result.id;
          resolvedPath = attempt;
          driveItemResolved = true;
          console.log(`Successfully located Excel file! Item ID: "${itemId}" (resolved path: "${resolvedPath}")`);
          break;
        }
      } catch (err: any) {
        console.warn(`File not found at path "${attempt}":`, err.message);
        fileResolveError = err;
      }
    }

    if (!driveItemResolved || !itemId) {
      return NextResponse.json(
        { error: `Could not locate your Excel file inside SharePoint. Checked paths: ${pathAttempts.map(p => `"${p}"`).join(', ')}. Please verify the file is uploaded. Error details: ${fileResolveError?.message || 'Unknown'}` },
        { status: 404 }
      );
    }

    // ==========================================
    // 4. Excel Workbook Sequential Read & ID Generation
    // ==========================================
    const workbookBaseUrl = `https://graph.microsoft.com/v1.0/sites/${siteId}/drive/items/${itemId}/workbook`;
    
    // Find the correct worksheet (prefer "Interns" if it exists, fallback to first worksheet)
    console.log('Retrieving worksheets list...');
    const worksheetsResult = await graphFetch(`${workbookBaseUrl}/worksheets`);
    const sheets: any[] = worksheetsResult.value || [];
    let sheetName = 'Interns';
    
    const hasInternsSheet = sheets.some((s: any) => s.name?.toLowerCase() === 'interns');
    if (hasInternsSheet) {
      sheetName = sheets.find((s: any) => s.name?.toLowerCase() === 'interns').name;
    } else {
      sheetName = sheets[0]?.name || 'Sheet1';
    }
    console.log(`Using active worksheet: "${sheetName}"`);

    let nextEmployeeId = 'LUM-INT-001';
    let nextRow = 1;

    try {
      // Get the used range to find the last populated row and read existing Employee IDs
      console.log(`Retrieving used range for worksheet "${sheetName}"...`);
      const usedRangeUrl = `${workbookBaseUrl}/worksheets('${sheetName}')/usedRange`;
      const rangeResult = await graphFetch(usedRangeUrl);

      // Parse the next empty row based on the address (e.g. Sheet1!A1:AB12)
      if (rangeResult.address) {
        const match = rangeResult.address.match(/(\d+)$/);
        if (match) {
          nextRow = parseInt(match[1], 10) + 1;
        }
      }

      // Parse values to find the last Employee ID (Column A / Column index 0)
      if (rangeResult.values && rangeResult.values.length > 1) {
        for (let i = rangeResult.values.length - 1; i >= 1; i--) {
          const empIdCell = rangeResult.values[i][0];
          if (empIdCell && typeof empIdCell === 'string') {
            const match = empIdCell.match(/LUM-INT-(\d+)/i);
            if (match) {
              const lastNum = parseInt(match[1], 10);
              const nextNum = lastNum + 1;
              nextEmployeeId = `LUM-INT-${String(nextNum).padStart(3, '0')}`;
              console.log(`Found last Employee ID in row ${i + 1}: "${empIdCell}". Incrementing next ID to: "${nextEmployeeId}"`);
              break;
            }
          }
        }
      }
    } catch (e: any) {
      console.warn('Could not read used range or values. Defaulting to first row / LUM-INT-001. Details:', e.message);
      nextRow = 1;
      nextEmployeeId = 'LUM-INT-001';
    }

    console.log(`Next Employee ID: "${nextEmployeeId}"`);
    console.log(`Next Empty Row Index: ${nextRow}`);

    // Generate server-side Official Email
    const cleanName = (data.fullName || '').trim().toLowerCase().replace(/\s+/g, '.');
    const officialEmail = cleanName ? `${cleanName}@lumzy.in` : '';

    // ==========================================
    // 5. Map Form Data to Columns A through AB (28 Columns)
    // ==========================================
    const rowValues = [
      nextEmployeeId,                      // Column A: Employee ID
      data.fullName || '',                 // Column B: Full Name
      data.personalEmail || '',            // Column C: Personal Email
      officialEmail,                       // Column D: Official Email (generated)
      data.phoneNumber || '',              // Column E: Phone Number
      data.alternatePhone || '',           // Column F: Alternate Phone
      data.department || '',               // Column G: Department
      data.roleTitle || '',                // Column H: Role / Title
      data.employmentType || 'Intern',     // Column I: Employment Type
      data.dateOfJoining || '',            // Column J: Date of Joining
      data.managerEmail || '',             // Column K: Manager Email
      data.workLocation || '',             // Column L: Work Location
      'Active',                            // Column M: Status
      '',                                  // Column N: Date of Exit (empty)
      '',                                  // Column O: Notes (empty)
      data.dob || '',                      // Column P: DOB
      data.tshirtSize || '',               // Column Q: T-shirt size
      data.addressLine1 || '',             // Column R: Address Line 1
      data.addressLine2 || '',             // Column S: Address Line 2
      data.city || '',                     // Column T: City
      data.state || '',                    // Column U: State
      data.pincode || '',                  // Column V: Pincode
      data.country || 'India',             // Column W: Country
      data.addressType || '',              // Column X: Address Type
      data.aadharNumber || '',             // Column Y: Aadhar Number
      data.panNumber || '',                // Column Z: PAN Number
      data.submittedAt || new Date().toISOString(), // Column AA: Submitted At
      '',                                  // Column AB: Blank/Reserved
    ];

    // Check that we have exactly 28 elements
    if (rowValues.length !== 28) {
      console.error(`Invalid rowValues length: ${rowValues.length}. Expected 28.`);
    }

    // Write directly to the worksheet range (guarantees perfect column ordering)
    const rangeAddress = `A${nextRow}:AB${nextRow}`;
    const updateRangeUrl = `${workbookBaseUrl}/worksheets('${sheetName}')/range(address='${rangeAddress}')`;
    
    console.log(`Writing onboarding data to worksheet range: ${rangeAddress}...`);
    await graphFetch(updateRangeUrl, {
      method: 'PATCH',
      body: JSON.stringify({
        values: [rowValues],
      }),
    });
    console.log('Successfully appended row to Excel worksheet!');

    return NextResponse.json({ 
      success: true, 
      message: 'Onboarding data successfully appended to SharePoint Excel.',
      employeeId: nextEmployeeId,
      officialEmail: officialEmail
    });
  } catch (error: any) {
    console.error('Submission processing error:', error);
    return NextResponse.json(
      { error: error.message || 'Internal Server Error' },
      { status: 500 }
    );
  }
}
