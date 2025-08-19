async function onNewMessageComposeHandler(event) { 
  const startInsertions = performance.now(); 
  console.log("START INSERTION")
  const userEmail = await getEmail();
  const isActivated = await checkSignatureActivation(userEmail);

  if (isActivated) {
    console.log('Signature is activated, proceeding to insert signature');
    console.log('Handing over to insertSignatureOnCompose...');
    await insertSignatureOnCompose(event);
  } else {
    console.log('Signature is NOT activated, skipping insertion');
    event.completed();
  }
  const totalTime = performance.now() - startInsertions;
  console.log(`TOTAL INSERTION TIME: ${totalTime.toFixed(2)}ms`);
}

async function insertSignatureOnCompose(event) {
  const startTime = performance.now();
  console.log('STARTING SIGNATURE INSERTION PROCESS');
  console.log('START TIME:', new Date().toISOString());
  
  let step1Time = 0;  
  let step2Time = 0;  
  let step3Time = 0;  
         
  try {
    const step1Start = performance.now();
    console.log('STEP 1: Getting signature data...');
    
    const signatureData = await getSignatureData();
    
    step1Time = performance.now() - step1Start;
    console.log(`STEP 1 COMPLETED: API calls in ${step1Time.toFixed(2)}ms`);
    console.log('Signature data received:', signatureData ? 'SUCCESS' : 'FAILED');
    
    if (!signatureData) {
      const totalTime = performance.now() - startTime;
      console.log('\n================== FAILED API CALL SUMMARY ==================');
      console.log(`STEP 1 (API Calls): ${step1Time.toFixed(2)}ms - FAILED HERE`);
      console.log('─────────────────────────────────────────────────────────────────');
      console.log(`TOTAL TIME BEFORE FAILURE: ${totalTime.toFixed(2)}ms`);
      console.log('================================================================\n');
      event.completed();
      return;
    }

    // Step 2: Generate signature HTML
    const step2Start = performance.now();
    console.log('STEP 2: Generating signature HTML...');
    
    const signatureHtml = await generateSignatureHtml(signatureData);
    
    step2Time = performance.now() - step2Start;
    console.log(`STEP 2 COMPLETED: HTML generation in ${step2Time.toFixed(2)}ms`);
    console.log('Signature HTML generated:', signatureHtml ? 'SUCCESS' : 'FAILED');

    if (!signatureHtml) {
      const totalTime = performance.now() - startTime;
      console.log('\n=============== 📊 FAILED HTML GENERATION SUMMARY ===============');
      console.log(`STEP 1 (API Calls): ${step1Time.toFixed(2)}ms`);
      console.log(`STEP 2 (HTML Generation): ${step2Time.toFixed(2)}ms - FAILED HERE`);
      console.log('─────────────────────────────────────────────────────────────────');
      console.log(`TOTAL TIME BEFORE FAILURE: ${totalTime.toFixed(2)}ms`);
      console.log('================================================================\n');
      event.completed();
      return;
    }

    // Step 3: Insert signature
    const step3Start = performance.now();
    console.log('STEP 3: Inserting signature into email...');
    console.log('Signature HTML size:', signatureHtml.length, 'characters');
    console.log('HTML preview (first 200 chars):', signatureHtml.substring(0, 200) + '...');
    
    const insertStartTime = performance.now();
    console.log('Starting Office.context.mailbox.item.body.setSelectedDataAsync...');

    Office.context.mailbox.item.body.setSelectedDataAsync(
      `<br><br><br><br><br>${signatureHtml}`,
      { coercionType: Office.CoercionType.Html },
      (insertResult) => {
        const insertCallbackTime = performance.now();
        step3Time = insertCallbackTime - step3Start;
        const officeApiTime = insertCallbackTime - insertStartTime;
        const totalTime = insertCallbackTime - startTime;

        console.log(`Office.js API call time: ${officeApiTime.toFixed(2)}ms`);
        console.log(`STEP 3 COMPLETED: Signature insertion in ${step3Time.toFixed(2)}ms`);
        console.log('Insert result status:', insertResult.status);
        
        if (insertResult.status !== Office.AsyncResultStatus.Succeeded) {
          console.error('Insert result error:', insertResult.error);
        }

        // COMPLETE TIMING SUMMARY
        console.log('\n=================== SIGNATURE INSERTION SUMMARY ===================');
        console.log(`STEP 1 (API Calls): ${step1Time.toFixed(2)}ms`);
        console.log(`STEP 2 (HTML Generation): ${step2Time.toFixed(2)}ms`);
        console.log(`STEP 3 (Signature Insertion): ${step3Time.toFixed(2)}ms`);
        console.log('─────────────────────────────────────────────────────────────────────');
        console.log(`TOTAL SIGNATURE TIME: ${totalTime.toFixed(2)}ms`);
        console.log('=====================================================================\n');
        
        if (insertResult.status === Office.AsyncResultStatus.Succeeded) {
          console.log('SUCCESS: Signature inserted successfully!');
        } else {
          console.error('FAILED: Failed to insert signature:', insertResult.error.message);
        }
        event.completed();
      }
    );

  } catch (error) {
    const totalTime = performance.now() - startTime;
    console.error('Error in insertSignatureOnCompose:', error);
    
    // 📊 ERROR TIMING SUMMARY
    console.log('\n==================== ERROR SUMMARY ====================');
    console.log(`STEP 1 (API Calls): ${step1Time.toFixed(2)}ms`);
    console.log(`STEP 2 (HTML Generation): ${step2Time.toFixed(2)}ms`);
    console.log('─────────────────────────────────────────────────────────────');
    console.log(`TOTAL TIME BEFORE ERROR: ${totalTime.toFixed(2)}ms`);
    console.log(`ERROR: ${error.message}`);
    console.log('=============================================================\n');
    
    event.completed();
  }
}

async function getSignatureData() {
  const functionStart = performance.now();
  console.log('API BREAKDOWN: Starting getSignatureData...');
  
  try {
    // Step 0: Check cache first
    const step0Start = performance.now();
    console.log('STEP 0: Checking signature cache...');
    
    // Get user email to check cache
    const userEmail = await getEmail();
    const step0Time = performance.now() - step0Start;
    
    if (userEmail) {
      const cachedSignature = await getCachedSignature(userEmail);
      console.log("Cached signature:", cachedSignature);
      if (cachedSignature) {
        const totalFunctionTime = performance.now() - functionStart;
        console.log(`STEP 0 COMPLETED: Found cached signature in ${step0Time.toFixed(2)}ms`);
        console.log(`CACHE HIT! Total time saved: ${totalFunctionTime.toFixed(2)}ms`);
        console.log(`Cache timestamp: ${new Date(cachedSignature.timestamp).toISOString()}`);
        
        return cachedSignature.signatureData;
      }
    }
    
    console.log(`STEP 0 COMPLETED: No cache found, proceeding with API calls (${step0Time.toFixed(2)}ms)`);
    
    // Step 1.1: Get Profile ID
    const step11Start = performance.now();
    console.log('STEP 1.1: Getting profile ID...');
    
    const profile_link = await getProfileID();
    //const profile_link = 'OEFtU1lpM0NzVUdvamRETzAzRFJsUT09';
    
    const step11Time = performance.now() - step11Start;
    console.log(`⏱STEP 1.1 COMPLETED: getProfileID in ${step11Time.toFixed(2)}ms`);

    if (!profile_link) {
      console.log('No profile link found');
      return null;
    }

    // Step 1.2: Get User Data
    const step12Start = performance.now();
    console.log('STEP 1.2: Getting user data...');
    
    const userData = await getUserData(profile_link);
    
    const step12Time = performance.now() - step12Start;
    console.log(`STEP 1.2 COMPLETED: getUserData in ${step12Time.toFixed(2)}ms`);
    
    if (!userData) {
      console.log('No user data found');
      return null;
    }

    // Step 1.3: Get User Parameters
    const step13Start = performance.now();
    console.log('STEP 1.3: Getting user parameters...');
    
    const parameters = await getUserParameters(userData.decoded_company_id);
    
    const step13Time = performance.now() - step13Start;
    console.log(`STEP 1.3 COMPLETED: getUserParameters in ${step13Time.toFixed(2)}ms`);
    
    if (!parameters) {
      console.log('No parameters found');
      return null;
    }

    // Step 1.4: Build Signature Data
    const step14Start = performance.now();
    console.log('📋TEP 1.4: Building signature data...');
    
    const result = await buildSignatureData(profile_link, userData, parameters);
    
    const step14Time = performance.now() - step14Start;
    const totalFunctionTime = performance.now() - functionStart;
    console.log(`STEP 1.4 COMPLETED: buildSignatureData in ${step14Time.toFixed(2)}ms`);
    console.log(`API BREAKDOWN TOTAL: ${totalFunctionTime.toFixed(2)}ms`);
    
    return result;
  } catch (error) {
    const totalFunctionTime = performance.now() - functionStart;
    console.error(`❌ Error getting signature data (after ${totalFunctionTime.toFixed(2)}ms):`, error);
    return null;
  }
}

async function buildSignatureData(profile_link, userData, parameters) {
  // Build the signature data structure similar to populateSignatureCard
  const data = {
    profile_link: profile_link,
    name: userData.user_name || "N/A",
    name_ar: userData.name_ar || "N/A", 
    title: userData.job_title || "N/A",
    job_title_ar: userData.job_title_ar || "N/A",
    company: userData.company_name || "N/A",
    email: userData.email || "N/A",
    phone: userData.phone || "N/A",
    extension: userData.extension || "N/A",
    website: userData.website || "N/A",
    address: userData.user_address || "N/A",
    profilepicture: userData.profilepicture || "N/A",
    company_bg_image: userData.company_bg_image || "N/A",
    company_locations: userData.company_locations || "N/A",
    parameters: parameters,
    apiData: userData,
    socialLinks: {
      facebook: userData.facebook || "",
      instagram: userData.instagram || "",
      twitter: userData.twitter || "",
      linkedin: userData.user_linkedin || "",
      whatsapp: userData.whatsapp || "",
      behance: userData.behance || "",
      dribble: userData.dribble || "",
      youtube: userData.youtube || "",
      snapchat: userData.snapchat || "",
      tiktok: userData.tiktok || "",
      reddit: userData.reddit || ""
    }
  };
  
  return data;
}

async function generateQRCode(url, size = 50) {
  try {
    // Use QR Server API instead of client-side libraries for better compatibility
    return `https://api.qrserver.com/v1/create-qr-code/?size=${size}x${size}&data=${encodeURIComponent(url)}`;
  } catch (error) {
    console.error('Error generating QR code:', error);
    return null;
  }
}

async function getCachedSignature(email) {
  try {
    const cacheKey = `rabt_signature_cache_${email}`;
    const cached = localStorage.getItem(cacheKey);
    
    if (!cached) {
      console.log(`📭 No cache found for ${email}`);
      return null;
    }
    
    const cacheData = JSON.parse(cached);
    const now = new Date().getTime();
    const cacheAge = now - cacheData.timestamp;
    
    // Cache expires after 24 hours (24 * 60 * 60 * 1000 = 86400000 ms)
    if (cacheAge < 86400000) {
      console.log(`✅ Found valid cache for ${email}, age: ${Math.round(cacheAge/1000/60)} minutes`);
      return cacheData;
    } else {
      console.log(`⏰ Cache expired for ${email}, age: ${Math.round(cacheAge/1000/60/60)} hours`);
      // Remove expired cache
      localStorage.removeItem(cacheKey);
      return null;
    }
  } catch (error) {
    console.error('Error getting cached signature:', error);
    return null;
  }
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);