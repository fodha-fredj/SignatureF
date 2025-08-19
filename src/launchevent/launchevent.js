
const { is } = require("core-js/core/object");

async function onNewMessageComposeHandler(event) { 
  const startInsertions = performance.now(); 
  console.log("START INSERTION")
  const userEmail = await getEmail();
  const isActivated = await checkSignatureActivation(userEmail);

  if (isActivated) {
    console.log('✅ Signature is activated, proceeding to insert signature');
    console.log('🔄 Handing over to insertSignatureOnCompose...');
    await insertSignatureOnCompose(event);
  } else {
    console.log('⚠️ Signature is NOT activated, skipping insertion');
    event.completed();
  }
  const totalTime = performance.now() - startInsertions;
  console.log(`TOTAL INSERTION TIME: ${totalTime.toFixed(2)}ms`);
}

async function insertSignatureOnCompose(event) {
  const startTime = performance.now();
  console.log('🎯 STARTING SIGNATURE INSERTION PROCESS');
  console.log('⏱️ START TIME:', new Date().toISOString());
  
  // Timing variables for final summary
  let step1Time = 0;  // API calls
  let step2Time = 0;  // HTML generation
  let step3Time = 0;  // Signature insertion
         
  try {
    // Step 1: Get signature data from API
    const step1Start = performance.now();
    console.log('📋 STEP 1: Getting signature data...');
    
    const signatureData = await getSignatureData();
    
    step1Time = performance.now() - step1Start;
    console.log(`⏱️ STEP 1 COMPLETED: API calls in ${step1Time.toFixed(2)}ms`);
    console.log('📊 Signature data received:', signatureData ? 'SUCCESS' : 'FAILED');
    
    if (!signatureData) {
      const totalTime = performance.now() - startTime;
      console.log('\n================== 📊 FAILED API CALL SUMMARY ==================');
      console.log(`⏱️ STEP 1 (API Calls): ${step1Time.toFixed(2)}ms - FAILED HERE`);
      console.log('─────────────────────────────────────────────────────────────────');
      console.log(`❌ TOTAL TIME BEFORE FAILURE: ${totalTime.toFixed(2)}ms`);
      console.log('================================================================\n');
      event.completed();
      return;
    }

    // Step 2: Generate signature HTML
    const step2Start = performance.now();
    console.log('📋 STEP 2: Generating signature HTML...');
    
    const signatureHtml = await generateSignatureHtmlForLaunchEvent(signatureData);
    
    step2Time = performance.now() - step2Start;
    console.log(`⏱️ STEP 2 COMPLETED: HTML generation in ${step2Time.toFixed(2)}ms`);
    console.log('🎨 Signature HTML generated:', signatureHtml ? 'SUCCESS' : 'FAILED');

    if (!signatureHtml) {
      const totalTime = performance.now() - startTime;
      console.log('\n=============== 📊 FAILED HTML GENERATION SUMMARY ===============');
      console.log(`⏱️ STEP 1 (API Calls): ${step1Time.toFixed(2)}ms`);
      console.log(`⏱️ STEP 2 (HTML Generation): ${step2Time.toFixed(2)}ms - FAILED HERE`);
      console.log('─────────────────────────────────────────────────────────────────');
      console.log(`❌ TOTAL TIME BEFORE FAILURE: ${totalTime.toFixed(2)}ms`);
      console.log('================================================================\n');
      event.completed();
      return;
    }

    // Step 3: Insert signature
    const step3Start = performance.now();
    console.log('📋 STEP 3: Inserting signature into email...');
    console.log('📏 Signature HTML size:', signatureHtml.length, 'characters');
    console.log('📄 HTML preview (first 200 chars):', signatureHtml.substring(0, 200) + '...');
    
    const insertStartTime = performance.now();
    console.log('⏳ Starting Office.context.mailbox.item.body.setSelectedDataAsync...');

    Office.context.mailbox.item.body.setSelectedDataAsync(
      `<br><br><br><br><br>${signatureHtml}`,
      { coercionType: Office.CoercionType.Html },
      (insertResult) => {
        const insertCallbackTime = performance.now();
        step3Time = insertCallbackTime - step3Start;
        const officeApiTime = insertCallbackTime - insertStartTime;
        const totalTime = insertCallbackTime - startTime;

        console.log(`⏱️ Office.js API call time: ${officeApiTime.toFixed(2)}ms`);
        console.log(`⏱️ STEP 3 COMPLETED: Signature insertion in ${step3Time.toFixed(2)}ms`);
        console.log('📊 Insert result status:', insertResult.status);
        
        if (insertResult.status !== Office.AsyncResultStatus.Succeeded) {
          console.error('❌ Insert result error:', insertResult.error);
        }

        // 📊 COMPLETE TIMING SUMMARY
        console.log('\n=================== 📊 SIGNATURE INSERTION SUMMARY ===================');
        console.log(`⏱️ STEP 1 (API Calls): ${step1Time.toFixed(2)}ms`);
        console.log(`⏱️ STEP 2 (HTML Generation): ${step2Time.toFixed(2)}ms`);
        console.log(`⏱️ STEP 3 (Signature Insertion): ${step3Time.toFixed(2)}ms`);
        console.log('─────────────────────────────────────────────────────────────────────');
        console.log(`🚀 TOTAL SIGNATURE TIME: ${totalTime.toFixed(2)}ms`);
        console.log('=====================================================================\n');
        
        if (insertResult.status === Office.AsyncResultStatus.Succeeded) {
          console.log('🎉 SUCCESS: Signature inserted successfully!');
        } else {
          console.error('❌ FAILED: Failed to insert signature:', insertResult.error.message);
        }
        event.completed();
      }
    );

  } catch (error) {
    const totalTime = performance.now() - startTime;
    console.error('❌ Error in insertSignatureOnCompose:', error);
    
    // 📊 ERROR TIMING SUMMARY
    console.log('\n==================== 📊 ERROR SUMMARY ====================');
    console.log(`⏱️ STEP 1 (API Calls): ${step1Time.toFixed(2)}ms`);
    console.log(`⏱️ STEP 2 (HTML Generation): ${step2Time.toFixed(2)}ms`);
    console.log('─────────────────────────────────────────────────────────────');
    console.log(`💥 TOTAL TIME BEFORE ERROR: ${totalTime.toFixed(2)}ms`);
    console.log(`💥 ERROR: ${error.message}`);
    console.log('=============================================================\n');
    
    event.completed();
  }
}

async function getSignatureData() {
  const functionStart = performance.now();
  console.log('📋 API BREAKDOWN: Starting getSignatureData...');
  
  try {
    // Step 0: Check cache first
    const step0Start = performance.now();
    console.log('💾 STEP 0: Checking signature cache...');
    
    // Get user email to check cache
    const userEmail = await getEmail();
    const step0Time = performance.now() - step0Start;
    
    if (userEmail) {
      const cachedSignature = await getCachedSignature(userEmail);
      console.log("Cached signature:", cachedSignature);
      if (cachedSignature) {
        const totalFunctionTime = performance.now() - functionStart;
        console.log(`✅ STEP 0 COMPLETED: Found cached signature in ${step0Time.toFixed(2)}ms`);
        console.log(`⚡ CACHE HIT! Total time saved: ${totalFunctionTime.toFixed(2)}ms`);
        console.log(`📅 Cache timestamp: ${new Date(cachedSignature.timestamp).toISOString()}`);
        
        return cachedSignature.signatureData;
      }
    }
    
    console.log(`📝 STEP 0 COMPLETED: No cache found, proceeding with API calls (${step0Time.toFixed(2)}ms)`);
    
    // Step 1.1: Get Profile ID
    const step11Start = performance.now();
    console.log('📋 STEP 1.1: Getting profile ID...');
    
    const profile_link = await getProfileID();
    //const profile_link = 'OEFtU1lpM0NzVUdvamRETzAzRFJsUT09';
    
    const step11Time = performance.now() - step11Start;
    console.log(`⏱️ STEP 1.1 COMPLETED: getProfileID in ${step11Time.toFixed(2)}ms`);

    if (!profile_link) {
      console.log('❌ No profile link found');
      return null;
    }

    // Step 1.2: Get User Data
    const step12Start = performance.now();
    console.log('📋 STEP 1.2: Getting user data...');
    
    const userData = await getUserData(profile_link);
    
    const step12Time = performance.now() - step12Start;
    console.log(`⏱️ STEP 1.2 COMPLETED: getUserData in ${step12Time.toFixed(2)}ms`);
    
    if (!userData) {
      console.log('❌ No user data found');
      return null;
    }

    // Step 1.3: Get User Parameters
    const step13Start = performance.now();
    console.log('📋 STEP 1.3: Getting user parameters...');
    
    const parameters = await getUserParameters(userData.decoded_company_id);
    
    const step13Time = performance.now() - step13Start;
    console.log(`⏱️ STEP 1.3 COMPLETED: getUserParameters in ${step13Time.toFixed(2)}ms`);
    
    if (!parameters) {
      console.log('❌ No parameters found');
      return null;
    }

    // Step 1.4: Build Signature Data
    const step14Start = performance.now();
    console.log('📋 STEP 1.4: Building signature data...');
    
    const result = await buildSignatureData(profile_link, userData, parameters);
    
    const step14Time = performance.now() - step14Start;
    const totalFunctionTime = performance.now() - functionStart;
    console.log(`⏱️ STEP 1.4 COMPLETED: buildSignatureData in ${step14Time.toFixed(2)}ms`);
    console.log(`⏱️ API BREAKDOWN TOTAL: ${totalFunctionTime.toFixed(2)}ms`);
    
    return result;
  } catch (error) {
    const totalFunctionTime = performance.now() - functionStart;
    console.error(`❌ Error getting signature data (after ${totalFunctionTime.toFixed(2)}ms):`, error);
    return null;
  }
}
// extract location from object
  function openFirstCompanyLocationOnMap(data) {
    if (!data.company_locations || data.company_locations.length === 0) {
        console.warn("No company locations available.");
        return;
    }

    const location = data.company_locations[0];
    console.log(`<Company locations first ob>: ${location}`);
    console.log(`Opening location: ${location.latitude}, ${location.longitude}`);
    const lat = location.latitude;
    const lng = location.longitude;

    const googleMapsUrl = `https://www.google.com/maps?q=${lat},${lng}`;

    return googleMapsUrl;
  }
// Simplified signature generation for launch events
async function generateSignatureHtmlForLaunchEvent(data) {
  try {
    // Get toggle data from parameters
    const toggleData = data.parameters?.toggle_data || {};
    
    // Generate QR code only if enabled - simplified for launch event
    let qrCodeDataURL = null;
    if (toggleData.qr_code) {
      const qrUrl = `https://rabt.digital/profile/?id=${data.profile_link}`;
      // Use a simple QR code service API instead of client-side generation
      qrCodeDataURL = `https://api.qrserver.com/v1/create-qr-code/?size=50x50&data=${encodeURIComponent(qrUrl)}`;
    }
    
    const iconBase64 = await getSocialIconsBase64();
    const contactBase64 = await getContactIconsBase64();
    
    // Build social icons HTML - Add all social media platforms
    const socialIcons = [];
    if (toggleData.company_socials) {
      if (iconBase64.facebook && data.socialLinks.facebook && data.socialLinks.facebook.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.facebook}" style="text-decoration: none;"><img src="${iconBase64.facebook}" alt="Facebook" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.instagram && data.socialLinks.instagram && data.socialLinks.instagram.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.instagram}" style="text-decoration: none;"><img src="${iconBase64.instagram}" alt="Instagram" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.linkedin && data.socialLinks.linkedin && data.socialLinks.linkedin.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.linkedin}" style="text-decoration: none;"><img src="${iconBase64.linkedin}" alt="LinkedIn" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.twitter && data.socialLinks.twitter && data.socialLinks.twitter.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.twitter}" style="text-decoration: none;"><img src="${iconBase64.twitter}" alt="Twitter" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.whatsapp && data.socialLinks.whatsapp && data.socialLinks.whatsapp.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.whatsapp}" style="text-decoration: none;"><img src="${iconBase64.whatsapp}" alt="WhatsApp" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.behance && data.socialLinks.behance && data.socialLinks.behance.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.behance}" style="text-decoration: none;"><img src="${iconBase64.behance}" alt="Behance" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.dribbble && data.socialLinks.dribble && data.socialLinks.dribble.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.dribble}" style="text-decoration: none;"><img src="${iconBase64.dribbble}" alt="Dribbble" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.reddit && data.socialLinks.reddit && data.socialLinks.reddit.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.reddit}" style="text-decoration: none;"><img src="${iconBase64.reddit}" alt="Reddit" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.youtube && data.socialLinks.youtube && data.socialLinks.youtube.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.youtube}" style="text-decoration: none;"><img src="${iconBase64.youtube}" alt="YouTube" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.snapchat && data.socialLinks.snapchat && data.socialLinks.snapchat.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.snapchat}" style="text-decoration: none;"><img src="${iconBase64.snapchat}" alt="Snapchat" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
      if (iconBase64.tiktok && data.socialLinks.tiktok && data.socialLinks.tiktok.trim() !== "") {
        socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                      <a href="${data.socialLinks.tiktok}" style="text-decoration: none;"><img src="${iconBase64.tiktok}" alt="TikTok" style="width: 20px; height: 20px; display: block;"></a></div>`);
      }
    }
    
    // Build contact information
    const contactItems = buildContactItems(data, toggleData, contactBase64, false);
    const contactLines = buildContactLines(contactItems);
    
    // Use colors from data object or defaults
    const primaryColor = data.parameters?.color_data?.primary || "#333";
    const secondaryColor = data.parameters?.color_data?.secondary || "#555";
    
    // Get company location link
    let companyLocationLink = '';
    if (data.company_locations && Array.isArray(data.company_locations) && data.company_locations.length > 0) {
      const location = data.company_locations[0];
      if (location.address) {
        companyLocationLink = openFirstCompanyLocationOnMap(data);
      }
    }
    
    // Return the same signature HTML structure as in taskpane.js with proper fonts
    return `<br><br><br><br><br>
    <table style="font-style: normal; width: 320px; border-collapse: collapse; border: 1px solid #eee; box-shadow: 0 2px 10px rgba(0,0,0,0.1); border-radius: 8px; overflow: hidden;">
      <tr>
        <td style="padding: 0; text-align: center; line-height: 0; width: 320px; height: 80px; overflow: hidden;" width="320" height="80">
          <img src="${data.company_bg_image}" alt="Banner" style="width: auto; height: 80px; min-width: 320px; display: block; border: 0; margin: 0 auto;" border="0">
        </td>
      </tr>
      <tr>
        <td style="padding: 15px;">
          <table style="width: 100%; border-collapse: collapse;">
            <tr>
              <!-- Profile Photo and QR Code at same level -->
              ${toggleData.picture == 1 ? `
              <td style="width: 20px; text-align: left; vertical-align: center; horizontal-align: center;">
                <img src="${data.profilepicture && data.profilepicture.trim() !== "" && data.profilepicture !== "N/A" ? data.profilepicture : (data.company_bg_image && data.company_bg_image.trim() !== "" ? data.company_bg_image : "../../assets/profile.png")}" alt="Profile" style="border-radius: 50%; width: 70px; height: 70px; object-fit: cover;">
              </td>` : `
              <!-- Name and Title when no avatar - full width -->
              <td style="padding-left: 10px; text-align: left;">
                <div style="pointer-events: none; user-select: none;">
                  ${toggleData.name_en ? `<p style="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: roboto; font-style: normal;">
                    ${data.name}
                  </p>` : ''}
                  ${toggleData.name_ar ? `<p sstyle="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: 'Sans', sans-serif; font-style: normal;">
                    ${data.name_ar}
                  </p>` : ''}
                  ${(toggleData.position_en || toggleData.position_ar) ? `<p style="margin: 4px 0; font-size: 14px; color: ${secondaryColor}; font-family: roboto; font-style: normal;">
                    ${toggleData.position_en ? data.title : ''}${(toggleData.position_en && toggleData.position_ar) ? ' ' : ''}${toggleData.position_ar ? data.job_title_ar : ''}
                  </p>` : ''}
                  ${toggleData.company_name ? `<p style="color: ${secondaryColor}; margin: 4px 0; font-family: roboto; font-style: normal;">at <a href="${companyLocationLink}" style="color: ${secondaryColor}; text-decoration: none; font-family: roboto; font-style: normal;"><b style="margin: 0; font-size: 15px; font-style: normal;">${data.company}</b></a></p>` : ''}
                </div>
              </td>`}
              <!-- QR Code (conditional) -->
              ${toggleData.qr_code && qrCodeDataURL ? `
              <td style="text-align: right; vertical-align: top;"> 
                <div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 8px; padding: 12px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); min-width: max-content; width: auto;">
                  <a href="https://rabt.digital/profile/?id=${data.profile_link}"><img src="${qrCodeDataURL}" alt="QR Code" style="width: 50px; height: 50px; display: block;"></a>
                  <a href="https://rabt.digital/profile/?id=${data.profile_link}" style="text-decoration: none;"><div style="font-size: 8px; color: ${primaryColor}; margin-top: 3px; white-space: nowrap; line-height: 1.2; font-weight: 500; font-family: roboto; font-style: normal;">Let's Connect</div></a>
                </div>       
              </td>` : '<td></td>'}
            </tr>
            ${toggleData.picture == 1 ? `
            <tr>
              <!-- Name and Title when avatar is present - positioned below avatar -->
              <td colspan="2" style="padding-left: 10px; padding-top: 10px; text-align: left;">
                <div style="pointer-events: none; user-select: none;">
                  ${toggleData.name_en ? `<p style="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: roboto; font-style: normal;">
                    ${data.name}
                  </p>` : ''}
                  ${toggleData.name_ar ? `<p style="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: sans; font-style: normal; ">
                    ${data.name_ar}
                  </p>` : ''}
                  ${(toggleData.position_en || toggleData.position_ar) ? `<p style="margin: 2px 0; font-size: 14px; color: ${secondaryColor}; font-family: roboto; font-style: normal;">
                    ${toggleData.position_en ? data.title : ''}${(toggleData.position_en && toggleData.position_ar) ? ' ' : ''}${toggleData.position_ar ? data.job_title_ar : ''}
                  </p>` : ''}
                  ${toggleData.company_name ? `<p style="color: ${secondaryColor}; font-family: roboto; font-style: normal;">at <a href="${companyLocationLink}" style="color: ${secondaryColor}; text-decoration: none; font-family: roboto; font-style: normal;"><b style="margin: 0; font-size: 13px; font-style: normal;">${data.company}</b></a></p>` : ''}
                </div>
              </td>
            </tr>` : ''}
          </table>
          
          <!-- Contact Info (conditional) -->
          ${contactLines.length > 0 ? `
          <table style="width: 100%; margin-top: 10px;">
            <tr>
              <td style="font-size: 11px; padding-left: 10px; line-height: 1.4; font-family: roboto; font-style: normal;">   
                ${contactLines.map(line => `<div style="white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-bottom: 2px; font-family: roboto; font-style: normal;">${line}</div>`).join('')}
              </td>
            </tr>
          </table>` : ''}

          <!-- Social Icons (conditional) -->
          ${socialIcons.length > 0 ? `
          <table style="margin: 10px 0; text-align: left;" align="left">
            <tr>
              <td style="text-align: left; padding-left: 10px;">
                ${socialIcons.join('')}
              </td>
            </tr>
          </table>` : ''}
        </td>
      </tr>
    </table>
    
    <!-- Footer Text (conditional) - moved outside main signature table -->
    ${data.parameters?.text_data?.description ? `
    <p style="font-size: 11px; color: #666; margin-top: 10px; padding-left: 10px; margin-bottom: 0; font-family: roboto; font-style: normal;">
      ${data.parameters.text_data.description}
    </p>` : ''}`;
  } catch (error) {
    console.error('Error generating signature HTML:', error);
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

// Helper function to build contact items
function buildContactItems(data, toggleData, contactBase64, showDefaults = false) {
  const contactItems = [];
  
  // 1. Email
  if (toggleData.email || showDefaults) {
    const emailValue = data.email && data.email !== "N/A" ? data.email : (showDefaults ? "your.email@company.com" : null);
    if (emailValue) {
      contactItems.push({
        icon: contactBase64.email,
        alt: "Email",
        text: emailValue,
        link: `mailto:${emailValue}`
      });
    }
  }
  
  // 2. Phone (without extension)
  if (toggleData.mobile || showDefaults) {
    const phoneValue = data.phone && data.phone !== "N/A" ? data.phone : (showDefaults ? "+1 (555) 123-4567" : null);
    if (phoneValue) {
      contactItems.push({
        icon: contactBase64.phone,
        alt: "Phone",
        text: phoneValue,
        link: `tel:${phoneValue}`
      });
    }
  }
  
  // 3. Phone with Extension
  if (toggleData.extension || showDefaults) {
    const phoneValue = data.phone && data.phone !== "N/A" ? data.phone : (showDefaults ? "+1 (555) 123-4567" : null);
    const extensionValue = data.extension && data.extension !== "N/A" ? data.extension : (showDefaults ? "123" : null);
    if (extensionValue) {
      contactItems.push({
        icon: contactBase64.phoneExt,
        alt: "Phone Extension",
        text: `${extensionValue}`,
        link: `tel:${extensionValue}`
      });
    }
  }
  
  // 4. Website
  if (toggleData.website || showDefaults) {
    const websiteValue = data.website && data.website !== "N/A" ? data.website : (showDefaults ? "www.company.com" : null);
    if (websiteValue) {
      contactItems.push({
        icon: contactBase64.website,
        alt: "Website",
        text: websiteValue,
        link: websiteValue.startsWith('http') ? websiteValue : `https://${websiteValue}`
      });
    }
  }
  
  // 5. Location
  if (toggleData.company_location || showDefaults) {
    const locationValue = data.address && data.address !== "N/A" ? data.address : 
                         (data.company_locations && data.company_locations !== "N/A" ? data.company_locations : 
                         (showDefaults ? "123 Business St, City, State 12345" : null));
    if (locationValue) {
      contactItems.push({
        icon: contactBase64.location,
        alt: "Location",
        text: locationValue,
        link: `https://maps.google.com/?q=${encodeURIComponent(locationValue)}`
      });
    }
  }
  
  return contactItems;
}

// Helper function to build contact lines - 2 per row with '|' separator
function buildContactLines(contactItems) {
  if (contactItems.length === 0) return [];
  
  const lines = [];
  for (let i = 0; i < contactItems.length; i += 2) {
    const item1 = contactItems[i];
    const item2 = contactItems[i + 1];
    
    let lineHtml = `<img src="${item1.icon}" alt="${item1.alt}" style="width: 12px; height: 12px; margin-right: 6px; vertical-align: middle;">
     <a href="${item1.link}" style="color: #555; text-decoration: none; font-family: 'Roboto';">${item1.text}</a>`;
    
    if (item2) {
      lineHtml += ` | <img src="${item2.icon}" alt="${item2.alt}" style="width: 12px; height: 12px; margin-right: 6px; vertical-align: middle;">
     <a href="${item2.link}" style="color: #555; text-decoration: none; font-family: 'Roboto';">${item2.text}</a>`;
    }
    
    lines.push(lineHtml);
  }
  
  return lines;
}

// QR Code generation function - using external API service for reliability
async function generateQRCode(url, size = 50) {
  try {
    // Use QR Server API instead of client-side libraries for better compatibility
    return `https://api.qrserver.com/v1/create-qr-code/?size=${size}x${size}&data=${encodeURIComponent(url)}`;
  } catch (error) {
    console.error('Error generating QR code:', error);
    return null;
  }
}

// Copy service functions for launch event context
async function getUserData(profileID) {
  try {
    const response = await fetch(`https://rabt.digital/wp-json/wp_get_user/v1/user/${profileID}`, {
      method: 'GET',
      headers: {
        'Cookie': 'lslb_backend=802e0484'
      }
    });
    
    if (response.ok) {
      const jsonResponse = await response.json();
      if (jsonResponse.status === 'success' && jsonResponse.data) {
        return jsonResponse.data;
      } else {
        console.error('Invalid response structure:', jsonResponse);
        return null;
      }
    } else {
      console.error(`GET request failed: ${response.status}`);
      return null;
    }
  } catch (error) {
    console.error('Error fetching user data:', error);
    return null;
  }
}

async function getUserParameters(decoded_company_id) {
  try {
    const response = await fetch(`https://rabt.digital/wp-json/custom/v1/company-signature?user_id=${decoded_company_id}`, {
      method: 'GET',
      headers: {
        'Cookie': 'lslb_backend=802e0484'
      }
    });
    
    if (response.ok) {
      const jsonResponse = await response.json();
      if (jsonResponse.success === true && jsonResponse.data) {
        return jsonResponse.data;
      } else {
        console.error('Invalid response structure:', jsonResponse);
        return null;
      }
    } else {
      console.error(`GET request failed: ${response.status}`);
      return null;
    }
  } catch (error) {
    console.error('Error fetching user parameters:', error);
    return null;
  }
}

async function getImageAsBase64(imagePath) {
  try {
    const response = await fetch(imagePath);
    if (!response.ok) {
      console.warn(`Failed to load image: ${imagePath}`);
      return null;
    }
    const blob = await response.blob();
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(reader.result);
      reader.readAsDataURL(blob);
    });
  } catch (error) {
    console.error(`Error loading image ${imagePath}:`, error);
    return null;
  }
}

async function getContactIconsBase64() {
  const iconPaths = {
    email: '../../assets/email.png',
    phone: '../../assets/smartphone.png',
    phoneExt: '../../assets/outgoing-call.png',
    website: '../../assets/web.png',
    location: '../../assets/location.png'
  };

  const base64Icons = {};
  
  for (const [contact, path] of Object.entries(iconPaths)) {
    const base64 = await getImageAsBase64(path);
    if (base64) {
      base64Icons[contact] = base64;
    } else {
      // Fallback to 13px SVG icons (same as taskpane.html contact icons)
      const iconSvgs = {
        email: `<svg xmlns="http://www.w3.org/2000/svg" width="13" height="13" viewBox="0 0 16 16" fill="#555"><path d="M2 3.5A1.5 1.5 0 013.5 2h9A1.5 1.5 0 0114 3.5v9a1.5 1.5 0 01-1.5 1.5h-9A1.5 1.5 0 012 12.5v-9zm1.5-.5a.5.5 0 00-.5.5v.793l5.146 3.292a.5.5 0 00.708 0L13 4.293V3.5a.5.5 0 00-.5-.5h-9z"/></svg>`,
        phone: `<svg xmlns="http://www.w3.org/2000/svg" width="13" height="13" viewBox="0 0 16 16" fill="#555"><path d="M3.654 1.328a.678.678 0 00-1.015-.063L1.605 2.3c-.483.484-.661 1.169-.45 1.77a17.568 17.568 0 004.168 6.608 17.569 17.569 0 006.608 4.168c.601.211 1.286.033 1.77-.45l1.034-1.034a.678.678 0 00-.063-1.015l-2.307-1.794a.678.678 0 00-.58-.122L9.98 10.93a.678.678 0 01-.78-.42l-.72-1.44a.678.678 0 01.42-.78l.498-.124a.678.678 0 00.122-.58L7.726 5.279a.678.678 0 00-1.015-.063L5.677 6.25a.678.678 0 01-.78-.42z"/></svg>`,
        phoneExt: `<svg xmlns="http://www.w3.org/2000/svg" width="13" height="13" viewBox="0 0 16 16" fill="#555"><path d="M3.925 1.745a.5.5 0 00-.812-.05L1.34 3.868a1.75 1.75 0 00-.22 2.062C2.728 8.814 6.186 12.272 9.07 13.88a1.75 1.75 0 002.062-.22l2.173-1.773a.5.5 0 00-.05-.812L11.73 10.23a.5.5 0 00-.614.062l-.907.907a.25.25 0 01-.348 0L7.73 9.067a.25.25 0 010-.348l.907-.907a.5.5 0 00.062-.614L7.854 5.673a.5.5 0 00-.812-.05L5.269 7.396a.25.25 0 01-.348 0l-.907-.907z"/><path d="M12.5 1a.5.5 0 01.5.5V2h.5a.5.5 0 010 1H13v.5a.5.5 0 01-1 0V3h-.5a.5.5 0 010-1H12v-.5a.5.5 0 01.5-.5z"/></svg>`,
        website: `<svg xmlns="http://www.w3.org/2000/svg" width="13" height="13" viewBox="0 0 16 16" fill="#555"><path d="M8 0C3.58 0 0 3.58 0 8s3.58 8 8 8 8-3.58 8-8-3.58-8-8-8zM5.53 7l.72-2.16A6.014 6.014 0 018 4.5c.65 0 1.28.1 1.87.24L10.47 7H5.53zM4.5 8l.72 2.16c-.28.65-.43 1.36-.43 2.1 0 .13.01.26.02.39A6.015 6.015 0 012 8h2.5zm3.5 6.5c-1.74 0-3.28-.71-4.4-1.85.01-.13.02-.26.02-.39 0-.74.15-1.45.43-2.1L5.53 9h4.94l1.48 1.16c.28.65.43 1.36.43 2.1 0 .13-.01.26-.02.39A5.985 5.985 0 018 14.5z"/></svg>`,
        location: `<svg xmlns="http://www.w3.org/2000/svg" width="13" height="13" viewBox="0 0 16 16" fill="#555"><path d="M8 16s6-5.686 6-10A6 6 0 002 6c0 4.314 6 10 6 10zm0-7a3 3 0 110-6 3 3 0 010 6z"/></svg>`
      };
      base64Icons[contact] = `data:image/svg+xml;base64,${btoa(iconSvgs[contact])}`;
    }
  }
  
  return base64Icons;
}

async function getSocialIconsBase64() {
  const iconPaths = {
    facebook: '../../assets/facebook.png',
    reddit: '../../assets/reddit.png',
    youtube: '../../assets/youtube.png',
    snapchat: '../../assets/snapchat.png',
    instagram: '../../assets/instagram.png',
    twitter: '../../assets/twitter.png',
    whatsapp: '../../assets/whatsapp.png',
    linkedin: '../../assets/linkedin.png',
    behance: '../../assets/behance.png',
    dribbble: '../../assets/dribble.png',
    tiktok: '../../assets/tiktok.png'
  };

  const base64Icons = {};
  
  for (const [platform, path] of Object.entries(iconPaths)) {
    const base64 = await getImageAsBase64(path);
    if (base64) {
      base64Icons[platform] = base64;
    } else {
      // Fallback to 20px SVG icons (same as taskpane.html social icons)
      const iconSvgs = {
        facebook: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#1877F2"><path d="M24 12.073c0-6.627-5.373-12-12-12s-12 5.373-12 12c0 5.99 4.388 10.954 10.125 11.854v-8.385H7.078v-3.47h3.047V9.43c0-3.007 1.792-4.669 4.533-4.669 1.312 0 2.686.235 2.686.235v2.953H15.83c-1.491 0-1.956.925-1.956 1.874v2.25h3.328l-.532 3.47h-2.796v8.385C19.612 23.027 24 18.062 24 12.073z"/></svg>`,
        instagram: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#E4405F"><path d="M12 2.163c3.204 0 3.584.012 4.85.07 3.252.148 4.771 1.691 4.919 4.919.058 1.265.069 1.645.069 4.849 0 3.205-.012 3.584-.069 4.849-.149 3.225-1.664 4.771-4.919 4.919-1.266.058-1.644.07-4.85.07-3.204 0-3.584-.012-4.849-.07-3.26-.149-4.771-1.699-4.919-4.92-.058-1.265-.07-1.644-.07-4.849 0-3.204.013-3.583.07-4.849.149-3.227 1.664-4.771 4.919-4.919 1.266-.057 1.645-.069 4.849-.069zm0-2.163c-3.259 0-3.667.014-4.947.072-4.358.2-6.78 2.618-6.98 6.98-.059 1.281-.073 1.689-.073 4.948 0 3.259.014 3.668.072 4.948.2 4.358 2.618 6.78 6.98 6.98 1.281.058 1.689.072 4.948.072 3.259 0 3.668-.014 4.948-.072 4.354-.2 6.782-2.618 6.979-6.98.059-1.28.073-1.689.073-4.948 0-3.259-.014-3.667-.072-4.947-.196-4.354-2.617-6.78-6.979-6.98-1.281-.059-1.69-.073-4.949-.073zm0 5.838c-3.403 0-6.162 2.759-6.162 6.162s2.759 6.163 6.162 6.163 6.162-2.759 6.162-6.163c0-3.403-2.759-6.162-6.162-6.162zm0 10.162c-2.209 0-4-1.79-4-4 0-2.209 1.791-4 4-4s4 1.791 4 4c0 2.21-1.791 4-4 4zm6.406-11.845c-.796 0-1.441.645-1.441 1.44s.645 1.44 1.441 1.44c.795 0 1.439-.645 1.439-1.44s-.644-1.44-1.439-1.44z"/></svg>`,
        twitter: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#1DA1F2"><path d="M23.953 4.57a10 10 0 01-2.825.775 4.958 4.958 0 002.163-2.723c-.951.555-2.005.959-3.127 1.184a4.92 4.92 0 00-8.384 4.482C7.69 8.095 4.067 6.13 1.64 3.162a4.822 4.822 0 00-.666 2.475c0 1.71.87 3.213 2.188 4.096a4.904 4.904 0 01-2.228-.616v.06a4.923 4.923 0 003.946 4.827 4.996 4.996 0 01-2.212.085 4.936 4.936 0 004.604 3.417 9.867 9.867 0 01-6.102 2.105c-.39 0-.779-.023-1.17-.067a13.995 13.995 0 007.557 2.209c9.053 0 13.998-7.496 13.998-13.985 0-.21 0-.42-.015-.63A9.935 9.935 0 0024 4.59z"/></svg>`,
        whatsapp: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#25D366"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893A11.821 11.821 0 0020.465 3.488"/></svg>`,
        linkedin: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#0A66C2"><path d="M20.447 20.452h-3.554v-5.569c0-1.328-.027-3.037-1.852-3.037-1.853 0-2.136 1.445-2.136 2.939v5.667H9.351V9h3.414v1.561h.046c.477-.9 1.637-1.85 3.37-1.85 3.601 0 4.267 2.37 4.267 5.455v6.286zM5.337 7.433c-1.144 0-2.063-.926-2.063-2.065 0-1.138.92-2.063 2.063-2.063 1.14 0 2.064.925 2.064 2.063 0 1.139-.925 2.065-2.064 2.065zm1.782 13.019H3.555V9h3.564v11.452zM22.225 0H1.771C.792 0 0 .774 0 1.729v20.542C0 23.227.792 24 1.771 24h20.451C23.2 24 24 23.227 24 22.271V1.729C24 .774 23.2 0 22.222 0h.003z"/></svg>`,
        behance: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#1769FF"><path d="M22.71 4.79H18.21V6.58H22.71V4.79zM10.44 10.67C11.32 10.1 11.83 9.23 11.83 8.14C11.83 6.25 10.44 4.79 7.85 4.79H1.29V19.21H8.14C10.93 19.21 13.14 17.69 13.14 15.1C13.14 13.5 12.34 12.14 10.44 10.67zM4.79 7.85H7.21C8.14 7.85 8.76 8.35 8.76 9.29C8.76 10.23 8.14 10.73 7.21 10.73H4.79V7.85zM7.85 16.15H4.79V13.07H7.85C8.97 13.07 9.69 13.68 9.69 14.61C9.69 15.54 8.97 16.15 7.85 16.15zM22.71 12C22.71 9.79 21.14 8.14 18.86 8.14C16.57 8.14 15 9.79 15 12C15 14.21 16.57 15.86 18.86 15.86C20.64 15.86 22.07 14.93 22.5 13.5H20.36C20.07 14.14 19.5 14.5 18.86 14.5C17.93 14.5 17.36 13.93 17.36 12.86H22.64C22.68 12.57 22.71 12.29 22.71 12zM17.36 11.14C17.36 10.07 17.93 9.5 18.86 9.5C19.79 9.5 20.36 10.07 20.36 11.14H17.36z"/></svg>`,
        dribbble: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#EA4C89"><path d="M12 24C5.385 24 0 18.615 0 12S5.385 0 12 0s12 5.385 12 12-5.385 12-12 12zm10.12-10.358c-.35-.11-3.17-.953-6.384-.438 1.34 3.684 1.887 6.684 1.992 7.308 2.3-1.555 3.936-4.02 4.395-6.87zm-6.115 7.808c-.153-.9-.75-4.032-2.19-7.77l-.066.02c-5.79 2.015-7.86 6.025-8.04 6.4 1.73 1.358 3.92 2.166 6.29 2.166 1.42 0 2.77-.29 4-.816zm-11.62-2.58c.232-.4 3.045-5.055 8.332-6.765.135-.045.27-.084.405-.12-.26-.585-.54-1.167-.832-1.74C7.17 11.775 2.206 11.71 1.756 11.7l-.004.312c0 2.633.998 5.037 2.634 6.855zm-2.42-8.955c.46.008 4.683.026 9.477-1.248-1.698-3.018-3.53-5.558-3.8-5.928-2.868 1.35-5.01 3.99-5.676 7.17zM9.6 2.052c.282.38 2.145 2.914 3.822 6 3.645-1.365 5.19-3.44 5.373-3.702-1.81-1.61-4.19-2.586-6.795-2.586-.825 0-1.63.1-2.4.285zm10.335 3.483c-.218.29-1.935 2.493-5.724 4.04.24.49.47.985.68 1.486.08.18.15.36.22.53 3.41-.43 6.8.26 7.14.33-.02-2.42-.88-4.64-2.31-6.38z"/></svg>`,
        tiktok: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#000000"><path d="M12.525.02c1.31-.02 2.61-.01 3.91-.02.08 1.53.63 3.09 1.75 4.17 1.12 1.11 2.7 1.62 4.24 1.79v4.03c-1.44-.05-2.89-.35-4.2-.97-.57-.26-1.1-.59-1.62-.93-.01 2.92.01 5.84-.02 8.75-.08 1.4-.54 2.79-1.35 3.94-1.31 1.92-3.58 3.17-5.91 3.21-1.43.08-2.86-.31-4.08-1.03-2.02-1.19-3.44-3.37-3.65-5.71-.02-.5-.03-1-.01-1.49.18-1.9 1.12-3.72 2.58-4.96 1.66-1.44 3.98-2.13 6.15-1.72.02 1.48-.04 2.96-.04 4.44-.99-.32-2.15-.23-3.02.37-.63.41-1.11 1.04-1.36 1.75-.21.51-.15 1.07-.14 1.61.24 1.64 1.82 3.02 3.5 2.87 1.12-.01 2.19-.66 2.77-1.61.19-.33.4-.67.41-1.06.1-1.79.06-3.57.07-5.36.01-4.03-.01-8.05.02-12.07z"/></svg>`,
        snapchat: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#FFFC00"><path d="M12.017 0C5.396 0 .029 5.367.029 11.987c0 5.079 3.158 9.417 7.618 11.174-.105-.949-.199-2.403.041-3.439.219-.937 1.219-5.175 1.219-5.175s-.31-.623-.31-1.518c0-1.422.824-2.482 1.851-2.482.873 0 1.295.653 1.295 1.436 0 .875-.553 2.184-.842 3.396-.239 1.013.507 1.838 1.504 1.838 1.804 0 3.188-1.904 3.188-4.657 0-2.435-1.751-4.139-4.252-4.139-2.897 0-4.596 2.172-4.596 4.417 0 .875.336 1.815.757 2.323.083.101.095.19.07.293-.077.321-.248 1.011-.282 1.152-.043.184-.141.223-.326.134-1.249-.581-2.03-2.407-2.03-3.874 0-3.154 2.292-6.052 6.608-6.052 3.469 0 6.165 2.473 6.165 5.776 0 3.447-2.173 6.22-5.19 6.22-1.013 0-1.969-.527-2.292-1.155l-.623 2.378c-.226.869-.835 1.958-1.244 2.621.937.29 1.931.446 2.962.446 6.624 0 11.99-5.367 11.99-11.987C24.007 5.367 18.641.001.017 0z"/></svg>`,
        youtube: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#FF0000"><path d="M23.498 6.186a3.016 3.016 0 0 0-2.122-2.136C19.505 3.545 12 3.545 12 3.545s-7.505 0-9.377.505A3.017 3.017 0 0 0 .502 6.186C0 8.07 0 12 0 12s0 3.93.502 5.814a3.016 3.016 0 0 0 2.122 2.136c1.871.505 9.376.505 9.376.505s7.505 0 9.377-.505a3.015 3.015 0 0 0 2.122-2.136C24 15.93 24 12 24 12s0-3.93-.502-5.814zM9.545 15.568V8.432L15.818 12l-6.273 3.568z"/></svg>`,
        reddit: `<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="#FF4500"><path d="M12 0A12 12 0 0 0 0 12a12 12 0 0 0 12 12 12 12 0 0 0 12-12A12 12 0 0 0 12 0zm5.01 4.744c.688 0 1.25.561 1.25 1.249a1.25 1.25 0 0 1-2.498.056l-2.597-.547-.8 3.747c1.824.07 3.48.632 4.674 1.488.308-.309.73-.491 1.207-.491.968 0 1.754.786 1.754 1.754 0 .716-.435 1.333-1.01 1.614a3.111 3.111 0 0 1 .042.52c0 2.694-3.13 4.87-7.004 4.87-3.874 0-7.004-2.176-7.004-4.87 0-.183.015-.366.043-.534A1.748 1.748 0 0 1 4.028 12c0-.968.786-1.754 1.754-1.754.463 0 .898.196 1.207.49 1.207-.883 2.878-1.43 4.744-1.487l.885-4.182a.342.342 0 0 1 .14-.197.35.35 0 0 1 .238-.042l2.906.617a1.214 1.214 0 0 1 1.108-.701zM9.25 12C8.561 12 8 12.562 8 13.25c0 .687.561 1.248 1.25 1.248.687 0 1.248-.561 1.248-1.249 0-.688-.561-1.249-1.249-1.249zm5.5 0c-.687 0-1.248.561-1.248 1.25 0 .687.561 1.248 1.249 1.248.688 0 1.249-.561 1.249-1.249 0-.687-.562-1.249-1.25-1.249zm-5.466 3.99a.327.327 0 0 0-.231.094.33.33 0 0 0 0 .463c.842.842 2.484.913 2.961.913.477 0 2.105-.056 2.961-.913a.361.361 0 0 0 .029-.463.33.33 0 0 0-.464 0c-.547.533-1.684.73-2.512.73-.828 0-1.979-.196-2.513-.73a.326.326 0 0 0-.231-.095z"/></svg>`
      };
      base64Icons[platform] = `data:image/svg+xml;base64,${btoa(iconSvgs[platform])}`;
    }
  }
  
  return base64Icons;
}

// Get user email from Office context
async function getEmail() {
  try {
    // Primary method: Direct access to user profile (most reliable in launch events)
    if (Office.context.mailbox.userProfile && Office.context.mailbox.userProfile.emailAddress) {
      const email = Office.context.mailbox.userProfile.emailAddress;
      console.log('Current user email (direct access):', email);
      return email;
    }

    // Fallback method: Try to get user identity token (may fail in launch events)
    console.log('Trying fallback method: getUserIdentityTokenAsync...');
    
    return new Promise((resolve, reject) => {
      Office.context.mailbox.getUserIdentityTokenAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          try {
            // Extract email from the token
            const token = result.value;
            const base64Url = token.split('.')[1];
            const base64 = base64Url.replace(/-/g, '+').replace(/_/g, '/');
            const jsonPayload = decodeURIComponent(atob(base64).split('').map(c => 
              '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2)
            ).join(''));
            
            const payload = JSON.parse(jsonPayload);
            resolve(payload.smtp || payload.preferred_username || payload.email);
          } catch (error) {
            console.error('Error parsing user token:', error);
            resolve(null);
          }
        } else {
          console.error('Failed to get user identity token:', result.error);
          console.log('This is normal in launch events - continuing without token');
          resolve(null);
        }
      });
    });
    
  } catch (error) {
    console.error('Error fetching user email:', error);
    return null;
  }
}

// Get user profile ID from Office context
async function getProfileID() {
  try {
    const formData = new FormData();
    formData.append('email', await getEmail());

    const response = await fetch('https://rabt.digital/wp-json/wp_email/v1/get_name/', {
      method: 'POST',
      headers: {
        'Cookie': 'lslb_backend=802e0484'
      },
      body: formData
    });
    
    if (response.ok) {
      const jsonResponse = await response.json();
      if (jsonResponse.status === 'success' && jsonResponse.data && jsonResponse.data.profile_link) {
        return jsonResponse.data.profile_link;
      } else {
        console.error('Invalid response structure:', jsonResponse);
        return null;
      }
    } else {
      console.error(`POST request failed: ${response.status}`);
      return null;
    }
  } catch (error) {
    console.error('Error fetching profile ID:', error);
    return null;
  }
}

// Cache signature functions using localStorage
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

// IMPORTANT: To ensure your add-in is supported in Outlook, remember to map the event handler name specified in the manifest to its JavaScript counterpart.
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);