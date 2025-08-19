/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, getProfileID, getUserData, getUserParameters, getImageAsBase64, getContactIconsBase64, getSocialIconsBase64 */

let signatureData = null;
let companyLocationLink = '';
Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    console.log('Office is ready');
    console.log('QRCode library available:', typeof QRCode !== 'undefined');
    console.log('qrcode-generator library available:', typeof qrcode !== 'undefined');
    
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "block";
    
    setTimeout(() => {
      console.log('After timeout - QRCode library:', typeof QRCode !== 'undefined');
      console.log('After timeout - qrcode-generator library:', typeof qrcode !== 'undefined');
      loadSignatureData();
    }, 1000);
    
    // Set up event listeners - Remove existing listeners first to prevent duplicates
    const insertBtn = document.getElementById("insert-signature-btn");
    const downloadBtn = document.getElementById("download-signature-btn");
    const previewBtn = document.getElementById("preview-signature-btn");
    const closeBtn = document.getElementById("close-preview-btn");
    const refreshBtn = document.getElementById("refresh-signature-btn");
    
    // Remove existing event listeners
    insertBtn.removeEventListener("click", insertSignature);
    insertBtn.removeEventListener("click", toggleSignatureActivation);
    if (downloadBtn) downloadBtn.removeEventListener("click", downloadSignatureAsHTML);
    if (refreshBtn) refreshBtn.removeEventListener("click", refreshSignatureData);
    
    // Add event listeners
    insertBtn.addEventListener("click", toggleSignatureActivation);
    if (downloadBtn) downloadBtn.addEventListener("click", downloadSignatureAsHTML);
    if (refreshBtn) refreshBtn.addEventListener("click", refreshSignatureData);
  }
});


/**
 * Fetch signature data from API
 */
async function loadSignatureData() {
  try {
    showLoadingSpinner(true);
    hideError();
    hideSignatureCard();
    
    // Step 1: POST request to get profile ID 
    const profile_link = await getProfileID();
    //const profile_link = 'OEFtU1lpM0NzVUdvamRETzAzRFJsUT09';
    if (!profile_link) {
      throw new Error('Failed to get profile ID - check your account on Rabt Web Site');
    }

    console.log(`Profile Link: ${profile_link}`);
    
    // Step 2: GET request to fetch user data 
    const userData = await getUserData(profile_link);
    if (!userData) {
      throw new Error('Failed to get user data');
    }
    
    console.log(`Decoded Company Id: ${userData.decoded_company_id}`);


    // Step 3: GET request to fetch user parameters
    const parameters = await getUserParameters(userData.decoded_company_id);
    if (!parameters) {
      throw new Error('Failed to get parameters');
    }

    console.log(`Parameters: ${JSON.stringify(parameters)}`);

    await populateSignatureCard(profile_link, userData, parameters);
    
    // Step 4: Check signature activation status and update button
    await updateActivationButton(userData.email);
    
    showSignatureCard();
    
  } catch (error) {
    console.error('Error loading signature data:', error);
    showError(`Failed to load signature data: ${error.message}`);
  } finally {
    showLoadingSpinner(false);
  }
}

/**
 * Build contact items array in specified order
 */
function buildContactItems(data, toggleData, contactBase64, showDefaults = false) {
  const contactItems = [];
  
  // 1. Email
  if (toggleData.email || showDefaults) {
    const emailValue = data.email && data.email !== "N/A" ? data.email : (showDefaults ? "your.email@company.com" : null);
    if (emailValue) {
      contactItems.push({
        icon: contactBase64.email,
        alt: "Email",
        content: `<a href="mailto:${emailValue}" style="color: #555; text-decoration: none; font-family: 'Roboto', sans-serif;">${emailValue}</a>`,
        isLink: true
      });
    }
  }
  
  // 2. Phone
  if (toggleData.mobile || showDefaults) {
    const phoneValue = data.phone && data.phone !== "N/A" ? data.phone : (showDefaults ? "N/A" : null);
    if (phoneValue) {
      contactItems.push({
        icon: contactBase64.phone,
        alt: "Phone",
        content: `<span style="color: #555; font-family: 'Roboto', sans-serif;">${phoneValue}</span>`,
        isLink: false
      });
    }
  }
  
  // 3. Extension (separate from phone)
  if (toggleData.extension || showDefaults) {
    let extensionValue = data.extension && data.extension !== "N/A" ? data.extension : (showDefaults ? "N/A" : null);
    
    // Remove "EXT" or "ext" text from the extension value
    if (extensionValue && extensionValue !== "N/A") {
      extensionValue = extensionValue.replace(/ext\.?\s*/gi, '').trim();
    }
    
    if (extensionValue) {
      contactItems.push({
        icon: contactBase64.phoneExt,
        alt: "Extension",
        content: `<span style="color: #555; font-family: 'Roboto', sans-serif;">${extensionValue}</span>`,
        isLink: false
      });
    }
  }
  
  // 4. Website
  if (toggleData.company_website || showDefaults) {
    const websiteValue = data.website && data.website !== "N/A" ? data.website : (showDefaults ? "www.yourwebsite.com" : null);
    if (websiteValue) {
      contactItems.push({
        icon: contactBase64.website,
        alt: "Website",
        content: `<a href="https://${websiteValue}" target="_blank" style="color: #555; text-decoration: none; font-family: 'Roboto', sans-serif;">${websiteValue}</a>`,
        isLink: true
      });
    }
  }
  
  // 5. Location
  if (toggleData.company_location || showDefaults) {
    let addressValue = null;
    
    // Try to get address from company locations first
    if (data.company_locations && data.company_locations.length > 0 && data.company_locations[0].title) {
      addressValue = data.company_locations[0].title;
    } else if (showDefaults) {
      addressValue = "your.address";
    }
    
    if (addressValue) {
      contactItems.push({
        icon: contactBase64.location,
        alt: "Location",
        content: `<span style="color: #555; font-family: 'Roboto', sans-serif;">${addressValue}</span>`,
        isLink: false
      });
    }
  }
  
  return contactItems;
}

/**
 * Build contact lines with maximum 2 items per line
 */
function buildContactLines(contactItems, toggledata) {
  const contactLines = [];
  for (let i = 0; i < contactItems.length; i += 2) {
    const item1 = contactItems[i];
    const item2 = contactItems[i + 1];
    
    // Check if item1 is a location and wrap in link if so
    let item1Content = item1.content;
    if (item1.alt === "Location" && companyLocationLink) {
      item1Content = `<a href="${companyLocationLink}" style="color: #555; text-decoration: none; font-family: 'Roboto', sans-serif;">${item1.content}</a>`;
    }
    
    let line = `<img src="${item1.icon}" alt="${item1.alt}" style="width: 14px; height: 14px; vertical-align: middle; margin-right: 3px;"> ${item1Content}`;
    
    if (item2) {
      // Check if item2 is a location and wrap in link if so
      let item2Content = item2.content;
      if (item2.alt === "Location" && companyLocationLink) {
        item2Content = `<a href="${companyLocationLink}" style="color: #555; text-decoration: none; font-family: 'Roboto', sans-serif;">${item2.content}</a>`;
      }
      
      line += ` | <img src="${item2.icon}" alt="${item2.alt}" style="width: 14px; height: 14px; vertical-align: middle; margin-right: 3px;"> ${item2Content}`;
    }
    
    contactLines.push(line);
  }
  return contactLines;
}

/**
 * Populate the signature card with real API data
 */
async function populateSignatureCard(profile_link, data, parameters) {
  // Add error checking for DOM elements
  const userName = document.getElementById("user-name");
  const userNameAr = document.getElementById("user-name-ar");
  const userTitle = document.getElementById("user-title");
  const userCompany = document.getElementById("user-company");

  if (!userName) {
    console.error("Element with id 'user-name' not found");
    return;
  }
  if (!userTitle) {
    console.error("Element with id 'user-title' not found");
    return;
  }
  if (!userCompany) {
    console.error("Element with id 'user-company' not found");
    return;
  }
  
  // Get toggle data to determine what to display
  const toggleData = parameters?.toggle_data || {};
  const colorData = parameters?.color_data || {};
  
  // Debug color data
  console.log("=== Color Data Debug ===");
  console.log("colorData:", colorData);
  console.log("primary_color:", colorData.primary);
  console.log("secondary_color:", colorData.secondary);
  console.log("=== End Color Debug ===");

  userName.style.color = colorData.primary;
  userNameAr.style.color = colorData.primary;
  userCompany.style.color = colorData.primary;

  // Display name with Arabic support (English | Arabic)
  let nameDisplay = "";
  let nameDisplayAr = "";
  if (toggleData.name_en && toggleData.name_ar) {
    nameDisplay = `${data.user_name || "N/A"}`;
    nameDisplayAr = `${data.name_ar || "N/A"}`;
  } else if (toggleData.name_en) {
    nameDisplay = data.user_name || "N/A";
  } else if (toggleData.name_ar) {
    nameDisplayAr = data.name_ar || "N/A";
  } else {
    nameDisplay = data.user_name || "N/A"; // fallback
  }

  userName.textContent = nameDisplay;
  userName.style.fontFamily = "'Roboto', sans-serif"; 
  
  if (userNameAr) {
    userNameAr.textContent = nameDisplayAr;
    userNameAr.style.fontFamily = "'Sans', sans-serif"; 
  }
  // Apply primary color to name
  if (colorData.primary_color) {
    userName.style.color = colorData.primary_color;
    userNameAr.style.color = colorData.primary_color;
    console.log("Applied primary color to name:", colorData.primary_color);
  } else {
    console.log("No primary_color found, using default");
  }
  
  // Display title with Arabic support - combined on same line but with mixed fonts
  let titleDisplay = "";
  if (toggleData.position_en && toggleData.position_ar) {
    titleDisplay = `${data.job_title || "N/A"} ${data.job_title_ar || data.title_ar || "N/A"}`;
    userTitle.style.fontFamily = "'Roboto', 'Sans', sans-serif"; // Mixed content
  } else if (toggleData.position_en) {
    titleDisplay = data.job_title || "N/A";
    userTitle.style.fontFamily = "'Roboto', sans-serif"; // English only
  } else if (toggleData.position_ar) {
    titleDisplay = data.job_title_ar || data.title_ar || "N/A";
    userTitle.style.fontFamily = "'Sans', sans-serif"; // Arabic only
  } else {
    titleDisplay = data.job_title || "N/A"; // fallback
    userTitle.style.fontFamily = "'Roboto', sans-serif"; // Default fallback
  }
  
  userTitle.textContent = titleDisplay;
  
  // Hide the separate Arabic title element since we're combining them
  const userTitleAr = document.getElementById("user-title-ar");
  if (userTitleAr) {
    userTitleAr.style.display = "none";
  }
  // Apply secondary color to job title
  if (colorData.secondary_color) {
    userTitle.style.color = colorData.secondary_color;
    console.log("Applied secondary color to title:", colorData.secondary_color);
  } else {
    console.log("No secondary_color found, using default");
  }
  
  userCompany.textContent = (data.company_name || "N/A");
  userCompany.style.fontFamily = "'Roboto', sans-serif"; // Company name in English font
  // Apply primary color to company name as well
  if (colorData.primary_color) {
    userCompany.style.color = colorData.primary_color;
    console.log("Applied primary color to company:", colorData.primary_color);
  } else {
    console.log("No primary_color found for company, using default");
  }
  
  //update company link 
  companyLocationLink = openFirstCompanyLocationOnMap(data);
  console.log(`Company Location Link: ${companyLocationLink}`);
  
  // Debug profile picture data
  console.log("=== Profile Picture Debug ===");
  console.log("data.profilepicture:", data.profilepicture);
  console.log("data.company_bg_image:", data.company_bg_image);
  console.log("profilepicture exists:", data.profilepicture && data.profilepicture.trim() !== "");
  console.log("=== End Profile Picture Debug ===");
  // Update contact information with new formatting
  const contactContainer = document.querySelector('#signature-card table[style*="margin-top: 10px"] td');
  if (contactContainer) {
    // Get toggle data for contact display
    const toggleData = parameters?.toggle_data || {};
    const contactBase64 = await getContactIconsBase64();
    
    // Build contact items and lines using the same logic as signature generation
    // Use showDefaults=true for task pane display to show default values when data is missing
    const contactItems = buildContactItems(data, toggleData, contactBase64, true);
    const contactLines = buildContactLines(contactItems);
    
    // Update the contact container with new formatting
    if (contactLines.length > 0) {
      contactContainer.innerHTML = contactLines.map(line => 
        `<div style="white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-bottom: 2px; font-size: 12px; line-height: 1.4; font-family: 'Roboto', sans-serif;">${line}</div>`
      ).join('');
    } else {
      contactContainer.innerHTML = '<span style="color: #666; font-style: italic; font-family: \'Roboto\', sans-serif;">No contact information available</span>';
    }
  }

  // Legacy individual element updates (kept for backward compatibility)
  const emailElement = document.getElementById("user-email");
  if (emailElement && data.email) {
    emailElement.textContent = data.email;
    emailElement.href = "mailto:" + data.email;
  }
  
  const websiteElement = document.getElementById("user-website");
  if (websiteElement && data.website) {
    websiteElement.textContent = data.website;
    websiteElement.href = "https://" + data.website;
  }
  
  const phoneElement = document.getElementById("user-phone");
  if (phoneElement && data.phone) {
    phoneElement.textContent = data.phone;
  }

  const phoneExtElement = document.getElementById("user-phone-ext");
  if (phoneExtElement && data.extension) {
    phoneExtElement.textContent = data.extension;
  }
  
  
  const addressElement = document.getElementById("user-address");
  if (addressElement) {
    if (data.company_locations && data.company_locations.length > 0 && data.company_locations[0].title) {
      addressElement.textContent = data.company_locations[0].title;
    } else {
      addressElement.textContent = "Address not available";
    }
  }
  
  const userAvatar = document.getElementById("user-avatar");
  const avatarColumn = document.getElementById("avatar-column");
  const nameTitleColumn = document.getElementById("name-title-column");
  
  if (userAvatar && avatarColumn && nameTitleColumn) {
    if (toggleData.picture == 1) {
      // Show avatar
      if (data.profilepicture && data.profilepicture.trim() !== "") {
        userAvatar.src = data.profilepicture;
        userAvatar.style.display = "block";
      } else if (data.company_bg_image && data.company_bg_image.trim() !== "") {
        userAvatar.src = data.company_bg_image;
        userAvatar.style.display = "block";
      } else {
        userAvatar.src = "../../assets/profile.png";
        userAvatar.style.display = "block";
      }
      avatarColumn.style.display = "table-cell";
      
      // Standard layout with avatar
      nameTitleColumn.style.paddingLeft = "10px";
      userName.style.fontSize = "16px";
      userTitle.style.fontSize = "14px";
      userName.style.margin = "0";
      userTitle.style.margin = "2px 0";
      document.querySelector("#user-company").parentElement.style.margin = "0";
    } else {
      // Hide avatar
      userAvatar.style.display = "none";
      avatarColumn.style.display = "none";
      
      // Enhanced layout without avatar - full width with larger fonts
      nameTitleColumn.style.paddingLeft = "10px";
      userName.style.fontSize = "18px";
      userTitle.style.fontSize = "16px";
      userName.style.margin = "0";
      userTitle.style.margin = "4px 0";
      document.querySelector("#user-company").parentElement.style.margin = "4px 0";
      document.querySelector("#user-company").style.fontSize = "16px";
    }
  }
  
  const companyBgImage = document.getElementById("company-bg-image");
  if (companyBgImage && data.company_bg_image) {
    companyBgImage.src = data.company_bg_image;
  }
  
  // Update social media links
  const socialLinks = {
    'facebook-link': data.facebook,
    'instagram-link': data.instagram,
    'twitter-link': data.twitter,
    'linkedin-link': data.user_linkedin,
    'behance-link': data.behance,
    'dribble-link': data.dribble,
    'whatsapp-link': data.whatsapp,
    'tiktok-link': data.tiktok,
    'snapchat-link': data.snapchat,
    'reddit-link': data.reddit,
    'youtube-link': data.youtube,
  };
  
  Object.keys(socialLinks).forEach(linkId => {
    const linkElement = document.getElementById(linkId);
    if (linkElement) {  // Add null check here
      if (socialLinks[linkId] && socialLinks[linkId] !== "") {
        linkElement.style.opacity = "1";
        linkElement.style.cursor = "pointer";
        linkElement.onclick = () => window.open(socialLinks[linkId], '_blank');
      } else {
        linkElement.style.opacity = "0.3";
        linkElement.style.cursor = "not-allowed";
        linkElement.onclick = null;
      }
    } else {
      console.warn(`Element with id '${linkId}' not found in DOM`);
    }
  });
  
  // Store the data globally for signature generation 
  window.signatureData = {
    // Display fields
    profile_link: profile_link,
    name: data.user_name || "N/A",
    name_ar: data.user_name_ar || data.name_ar || "N/A",
    job_title_ar: data.job_title_ar || data.title_ar || "N/A",
    title: data.job_title || "N/A", 
    company: data.company_name || "Rabt Technologies",
    email: data.email || "N/A",
    phone: data.phone || "N/A",
    extension: data.extension || "N/A",
    website: data.website || "N/A",
    address: (data.company_locations && data.company_locations.length > 0 && data.company_locations[0].title) ? data.company_locations[0].title : "N/A",
    avatar: (data.profilepicture && data.profilepicture.trim() !== "") ? data.profilepicture : 
            (data.company_bg_image && data.company_bg_image.trim() !== "") ? data.company_bg_image : 
            document.getElementById("user-avatar").src,
    company_bg_image: data.company_bg_image || "",
    
    // Store original profile picture field for signature generation
    profilepicture: data.profilepicture || "",
    
    // Social media links
    socialLinks: {
      facebook: data.facebook || "",
      instagram: data.instagram || "",
      twitter: data.twitter || "",
      whatsapp: data.whatsapp || "",
      linkedin: data.user_linkedin || data.linkedin || "",
      behance: data.behance || "",
      dribble: data.dribble || "",
      tiktok: data.tiktok || "",
      reddit: data.reddit || "",
      youtube: data.youtube || "",
      snapchat: data.snapchat || ""
    },
    
    // Complete API response data 
    apiData: {
      user_id: data.user_id || "",
      is_admin: data.is_admin || false,
      decoded_user_id: data.decoded_user_id || "",
      decoded_company_id: data.decoded_company_id || "",
      extension: data.extension || "",
      profilepicture: data.profilepicture || "",
      profile_unlock: data.profile_unlock || 0,
      force_update_password: data.force_update_password || "no",
      sec_email: data.sec_email || "",
      sec_website: data.sec_website || "",
      appstore: data.appstore || [],
      playstore: data.playstore || [],
      webapps: data.webapps || [],
      appstore_title: data.appstore_title || "",
      playstore_title: data.playstore_title || ""
    },
    
    // Store company locations for signature generation
    company_locations: data.company_locations || [],
    
    // Company parameters for toggle control
    parameters: parameters || {},
    
    // Add color data for easy access
    colors: {
      primary: colorData.primary_color || "#333",
      secondary: colorData.secondary_color || "#555"
    }
  };
  
  // Update footer text with fetched data or fallback
  const footerElement = document.getElementById("footer-text");
  if (footerElement) {
    const footerText = parameters?.text_data?.description && parameters.text_data.description.trim() !== "" 
      ? parameters.text_data.description 
      : "Disclaimer would be displayed here.";
    footerElement.textContent = footerText;
    console.log("Footer text updated:", footerText);
  }
  
  // Generate and display QR code in the task pane
  await updateQRCodeDisplay(profile_link);
  
  // Debug Arabic fields
  console.log("=== Arabic Fields Debug ===");
  console.log("data.user_name_ar:", data.user_name_ar);
  console.log("data.name_ar:", data.name_ar);
  console.log("data.job_title_ar:", data.job_title_ar);
  console.log("data.title_ar:", data.title_ar);
  console.log("Final name_ar:", window.signatureData.name_ar);
  console.log("Final job_title_ar:", window.signatureData.job_title_ar);
  console.log("=== End Arabic Debug ===");
  
  console.log("API Data:", data);
  console.log("Mapped Signature Data:", window.signatureData);
}

/**
 * Update QR code display in the task pane
 */
async function updateQRCodeDisplay(profile_link) {
  try {
    let qrUrl = `https://rabt.digital/profile/?id=${profile_link}`;

    const qrCodeDataURL = await generateQRCode(qrUrl, 70);
    
    console.log("QR URL for task pane:", qrUrl);
    console.log("Generated QR code for task pane:", qrCodeDataURL ? "Success" : "Failed");
    
    if (qrCodeDataURL) {
      const qrCodeImg = document.getElementById("qr-code-img");
      console.log("QR code element found:", qrCodeImg ? "Yes" : "No");
      if (qrCodeImg) {
        qrCodeImg.src = qrCodeDataURL;
        console.log("QR code src updated");
      }
    }
  } catch (error) {
    console.error('Error updating QR code display:', error);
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
/**
 * Insert signature into email body
 */
async function insertSignature(profile_link) {
  if (!window.signatureData) {
    showError('No signature data available. Please wait for data to load.');
    return;
  }
  
  // Prevent multiple insertions by disabling the button
  const insertBtn = document.getElementById("insert-signature-btn");
  if (insertBtn.disabled) {
    return; // Already processing
  }
  
  try {
    // Disable button and show loading state
    insertBtn.disabled = true;
    insertBtn.innerHTML = '<i class="fas fa-spinner fa-spin me-2"></i>Inserting...';
    
    const signatureHtml = await generateSignatureHtml(window.signatureData);
    
    // Add some space above the signature
    const signatureWithSpace = `<br><br><br><br><br>${signatureHtml}`;
    
    // Use Promise to handle the async callback properly
    await new Promise((resolve, reject) => {
      Office.context.mailbox.item.body.setSelectedDataAsync(
        signatureWithSpace,
        { coercionType: Office.CoercionType.Html },
        (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            showSuccess('Signature inserted successfully!');
            resolve();
          } else {
            showError('Failed to insert signature: ' + result.error.message);
            reject(new Error(result.error.message));
          }
        }
      );
    });
  } catch (error) {
    console.error('Error inserting signature:', error);
    showError('Failed to insert signature. Please try again.');
  } finally {
    // Re-enable button and restore original text
    insertBtn.disabled = false;
    insertBtn.innerHTML = '<i class="fas fa-plus me-2"></i>Deactivate Signature';
  }
}

/**
 * Generate QR Code as base64 data URL with multiple fallback methods
 */
async function generateQRCode(url, size = 70) {
  try {
    console.log('Attempting to generate QR code for URL:', url);
    
    // Validate URL
    if (!url || url.trim() === '') {
      console.error('Invalid URL for QR code generation:', url);
      return null;
    }
    
    if (typeof QRCode !== 'undefined') {
      try {
        console.log('Trying QRCode library method 1');
        const qrCodeDataURL = await QRCode.toDataURL(url, {
          width: size,
          height: size,
          margin: 1,
          color: {
            dark: '#000000',
            light: '#FFFFFF'
          }
        });
        console.log('QR code generated successfully with method 1, length:', qrCodeDataURL ? qrCodeDataURL.length : 0);
        return qrCodeDataURL;
      } catch (error) {
        console.error('Method 1 failed:', error);
      }
    }
    
    if (typeof qrcode !== 'undefined') {
      try {
        console.log('Trying qrcode-generator library method 2');
        const qr = qrcode(0, 'M');
        qr.addData(url);
        qr.make();
        
        // Create canvas and draw QR code
        const canvas = document.createElement('canvas');
        const ctx = canvas.getContext('2d');
        const modules = qr.getModuleCount();
        const cellSize = Math.floor(size / modules);
        const canvasSize = cellSize * modules;
        
        canvas.width = canvasSize;
        canvas.height = canvasSize;
        
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvasSize, canvasSize);
        ctx.fillStyle = '#000000';
        
        for (let row = 0; row < modules; row++) {
          for (let col = 0; col < modules; col++) {
            if (qr.isDark(row, col)) {
              ctx.fillRect(col * cellSize, row * cellSize, cellSize, cellSize);
            }
          }
        }
        
        const dataURL = canvas.toDataURL('image/png');
        console.log('QR code generated successfully with method 2, length:', dataURL ? dataURL.length : 0);
        return dataURL;
      } catch (error) {
        console.error('Method 2 failed:', error);
      }
    }
    
    try {
      console.log('Trying Google Charts API method 3');
      const encodedUrl = encodeURIComponent(url);
      const googleChartsUrl = `https://chart.googleapis.com/chart?chs=${size}x${size}&cht=qr&chl=${encodedUrl}&choe=UTF-8`;
      
      // Convert the image to base64
      const response = await fetch(googleChartsUrl);
      if (response.ok) {
        const blob = await response.blob();
        return new Promise((resolve) => {
          const reader = new FileReader();
          reader.onloadend = () => {
            console.log('QR code generated successfully with method 3 (Google Charts)');
            resolve(reader.result);
          };
          reader.readAsDataURL(blob);
        });
      }
    } catch (error) {
      console.error('Method 3 (Google Charts) failed:', error);
    }
    
    console.log('All methods failed, creating placeholder');
    return createPlaceholderQR(size);
    
  } catch (error) {
    console.error('Error generating QR code:', error);
    console.error('Error details:', error.message);
    return createPlaceholderQR(size);
  }
}

/**
 * Create a placeholder QR code image
 */
function createPlaceholderQR(size = 70) {
  try {
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');
    canvas.width = size;
    canvas.height = size;
    
    // Create a simple pattern
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, size, size);
    ctx.fillStyle = '#000000';
    ctx.strokeStyle = '#000000';
    ctx.lineWidth = 2;
    
    // Draw border
    ctx.strokeRect(2, 2, size-4, size-4);
    
    // Draw simple pattern
    const cellSize = size / 10;
    for (let i = 0; i < 10; i++) {
      for (let j = 0; j < 10; j++) {
        if ((i + j) % 2 === 0) {
          ctx.fillRect(i * cellSize, j * cellSize, cellSize, cellSize);
        }
      }
    }
    
    console.log('Placeholder QR code created');
    return canvas.toDataURL('image/png');
  } catch (error) {
    console.error('Failed to create placeholder QR code:', error);
    return null;
  }
}

/**
 * Generate HTML signature from data 
 */
async function generateSignatureHtml(data) {
  // Get toggle data from parameters
  const toggleData = data.parameters?.toggle_data || {};
  const colorData = data.parameters?.color_data || {};
  console.log("Toggle data:", toggleData);

  // Debug logging for extension
  console.log('Extension debug info:');
  console.log('- data.extension:', data.extension);
  console.log('- data.apiData.extension:', data.apiData?.extension);
  console.log('- data.phone:', data.phone);
  console.log('- toggleData.mobile:', toggleData.mobile);
  console.log('- toggleData:', toggleData);
  
  // Debug Arabic toggles
  console.log('=== Arabic Toggles Debug ===');
  console.log('- toggleData.name_ar:', toggleData.name_ar);
  console.log('- toggleData.position_ar:', toggleData.position_ar);
  console.log('- data.name_ar:', data.name_ar);
  console.log('- data.job_title_ar:', data.job_title_ar);
  console.log('=== End Arabic Toggles Debug ===');
  
  // Determine QR URL based on toggle settings
  let qrUrl = `https://rabt.digital/profile/?id=${data.profile_link}`

  // Generate QR code only if enabled
  let qrCodeDataURL = null;
  if (toggleData.qr_code) {
    qrCodeDataURL = await generateQRCode(qrUrl, 50);
    console.log("QR URL for signature:", qrUrl);
    console.log("Generated QR code:", qrCodeDataURL ? "Success" : "Failed");
  }
  
  const iconBase64 = await getSocialIconsBase64();
  const contactBase64 = await getContactIconsBase64();
  
  // Build social icons HTML only if company_socials is enabled
  const socialIcons = [];
  if (toggleData.company_socials) {
    if (iconBase64.facebook && data.socialLinks.facebook) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.facebook}" style="text-decoration: none;"><img src="${iconBase64.facebook}" alt="Facebook" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.instagram && data.socialLinks.instagram) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.instagram}" style="text-decoration: none;"><img src="${iconBase64.instagram}" alt="Instagram" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.twitter && data.socialLinks.twitter) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.twitter}" style="text-decoration: none;"><img src="${iconBase64.twitter}" alt="Twitter" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.whatsapp && data.socialLinks.whatsapp) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.whatsapp}" style="text-decoration: none;"><img src="${iconBase64.whatsapp}" alt="WhatsApp" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.linkedin && data.socialLinks.linkedin) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.linkedin}" style="text-decoration: none;"><img src="${iconBase64.linkedin}" alt="LinkedIn" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.behance && data.socialLinks.behance) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.behance}" style="text-decoration: none;"><img src="${iconBase64.behance}" alt="Behance" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.dribbble && data.socialLinks.dribble) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.dribble}" style="text-decoration: none;"><img src="${iconBase64.dribbble}" alt="Dribbble" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.reddit && data.socialLinks.reddit) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.reddit}" style="text-decoration: none;"><img src="${iconBase64.reddit}" alt="Reddit" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.youtube && data.socialLinks.youtube) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.youtube}" style="text-decoration: none;"><img src="${iconBase64.youtube}" alt="YouTube" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.snapchat && data.socialLinks.snapchat) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.snapchat}" style="text-decoration: none;"><img src="${iconBase64.snapchat}" alt="Snapchat" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
    if (iconBase64.tiktok && data.socialLinks.tiktok) {
      socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                    <a href="${data.socialLinks.tiktok}" style="text-decoration: none;"><img src="${iconBase64.tiktok}" alt="TikTok" style="width: 20px; height: 20px; display: block;"></a></div>`);
    }
  }
  
  // Build contact information using helper functions
  // Use showDefaults=false for email signature (only show actual data)
  const contactItems = buildContactItems(data, toggleData, contactBase64, false);
  const contactLines = buildContactLines(contactItems);
  
  // Debug contact information for signature
  console.log("=== Contact Debug for Email Signature ===");
  console.log("data.company_locations:", data.company_locations);
  console.log("data.address:", data.address);
  console.log("toggleData.company_location:", toggleData.company_location);
  console.log("contactItems:", contactItems);
  console.log("contactLines:", contactLines);
  console.log("=== End Contact Debug ===");
  
  // Use colors from data object or defaults
  const primaryColor = data.parameters?.color_data?.primary || "#333";
  const secondaryColor = data.parameters?.color_data?.secondary || "#555";
  console.log("Primary Color:", primaryColor);
  console.log("Secondary Color:", secondaryColor);

  // Debug avatar fallback for signature
  console.log("=== Avatar Debug for Signature ===");
  console.log("data.avatar:", data.avatar);
  console.log("data.profilepicture:", data.profilepicture);
  console.log("Original profilepicture:", data.apiData?.profilepicture);
  console.log("Company bg image:", data.company_bg_image);
  console.log("=== End Avatar Debug ===");
  return `
    <table style="font-family: 'Roboto', sans-serif; font-style: normal; width: 320px; border-collapse: collapse; border: 1px solid #eee; box-shadow: 0 2px 10px rgba(0,0,0,0.1); border-radius: 8px; overflow: hidden;">
      <tr>
        <td style="padding: 0; text-align: center; position: relative; overflow: hidden;">
          <img src="${data.company_bg_image || 'https://your-domain.com/assets/banner.png'}" alt="Banner" style="width: 100%; height: 80px;object-position: center; display: block; border-top-left-radius: 8px; border-top-right-radius: 8px; min-width: 320px;">
        </td>
      </tr>
      <tr>
        <td style="padding: 15px;">
          <table style="width: 100%; border-collapse: collapse;">
            <tr>
              <!-- Profile Photo and QR Code at same level -->
              ${toggleData.picture == 1 ? `
              <td style="width: 20px; text-align: left; vertical-align: center; horizontal-align: center;">
                <img src="${data.profilepicture && data.profilepicture.trim() !== "" ? data.profilepicture : (data.company_bg_image && data.company_bg_image.trim() !== "" ? data.company_bg_image : "../../assets/profile.png")}" alt="Profile" style="border-radius: 50%; width: 70px; height: 70px;">
              </td>` : `
              <!-- Name and Title when no avatar - full width -->
              <td style="padding-left: 10px; text-align: left;">
                <div style="pointer-events: none; user-select: none;">
                  ${toggleData.name_en ? `<p style="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: 'Roboto', sans-serif; font-style: normal;">
                    ${data.name}
                  </p>` : ''}
                  ${toggleData.name_ar ? `<p style="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: 'Sans', sans-serif; font-style: normal;">
                    ${data.name_ar}
                  </p>` : ''}
                  ${(toggleData.position_en || toggleData.position_ar) ? `<p style="margin: 4px 0; font-size: 14px; color: ${secondaryColor}; font-family: ${toggleData.position_en && toggleData.position_ar ? "'Roboto', 'Sans', sans-serif" : toggleData.position_ar ? "'Sans', sans-serif" : "'Roboto', sans-serif"}; font-style: normal;">
                    ${toggleData.position_en ? data.title : ''}${(toggleData.position_en && toggleData.position_ar) ? ' ' : ''}${toggleData.position_ar ? data.job_title_ar : ''}
                  </p>` : ''}
                  ${toggleData.company_name ? `<p style="color: ${secondaryColor}; margin: 4px 0; font-family: 'Roboto', sans-serif; font-style: normal;">at <a href="${companyLocationLink}" style="color: ${secondaryColor}; text-decoration: none; font-family: 'Roboto', sans-serif; font-style: normal;"><b style="margin: 0; font-size: 15px; font-style: normal;">${data.company}</b></a></p>` : ''}
                </div>
              </td>`}
              <!-- QR Code (conditional) -->
              ${toggleData.qr_code && qrCodeDataURL ? `
              <td style="text-align: right; vertical-align: top;"> 
                <div style="    background-color: #f8f9fa;
    border: 1px solid #dee2e6;
    border-radius: 8px;
    padding: 12px;
    display: inline-block;
    text-align: center;
    box-shadow: 0 2px 4px rgba(0,0,0,0.05);
    min-width: max-content;
    width: auto;">
                  <a href="${qrUrl}" ><img src="${qrCodeDataURL}" alt="QR Code" style="width: 50px; height: 50px;"></a>
                  <a href="${qrUrl}" style="text-decoration: none;"><div style="font-size: 8px; color:${primaryColor}; margin-top: 3px; white-space: nowrap; line-height: 1.2; font-weight: 500; font-family: 'Roboto', sans-serif; font-style: normal;">Let's Connect</div></a>
                </div>       
              </td>` : '<td></td>'}
            </tr>
            ${toggleData.picture == 1 ? `
            <tr>
              <!-- Name and Title when avatar is present - positioned below avatar -->
              <td colspan="2" style="padding-left: 10px; padding-top: 10px; text-align: left;">
                <div style="pointer-events: none; user-select: none;">
                  ${toggleData.name_en ? `<p style="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: 'Roboto', sans-serif; font-style: normal;">
                    ${data.name}
                  </p>` : ''}
                  ${toggleData.name_ar ? `<p style="margin: 0; font-weight: bold; font-size: 14px; color: ${primaryColor}; font-family: 'Sans', sans-serif; font-style: normal;">
                    ${data.name_ar}
                  </p>` : ''}
                  ${(toggleData.position_en || toggleData.position_ar) ? `<p style="margin: 2px 0; font-size: 14px; color: ${secondaryColor}; font-family: ${toggleData.position_en && toggleData.position_ar ? "'Roboto', 'Sans', sans-serif" : toggleData.position_ar ? "'Sans', sans-serif" : "'Roboto', sans-serif"}; font-style: normal;">
                    ${toggleData.position_en ? data.title : ''}${(toggleData.position_en && toggleData.position_ar) ? ' ' : ''}${toggleData.position_ar ? data.job_title_ar : ''}
                  </p>` : ''}
                  ${toggleData.company_name ? `<p style="color: ${secondaryColor}; font-family: 'Roboto', sans-serif; font-style: normal;">at <a href="${companyLocationLink}" style="color: ${secondaryColor}; text-decoration: none; font-family: 'Roboto', sans-serif; font-style: normal;"><b style="margin: 0; font-size: 13px; font-style: normal;">${data.company}</b></a></p>` : ''}
                </div>
              </td>
            </tr>` : ''}
          </table>
          
          <!-- Contact Info (conditional) -->
          ${contactLines.length > 0 ? `
          <table style="width: 100%; margin-top: 10px;">
            <tr>
              <td style="font-size: 11px; padding-left: 10px; line-height: 1.4; font-family: 'Roboto', sans-serif; font-style: normal;">   
                ${contactLines.map(line => `<div style="white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-bottom: 2px; font-family: 'Roboto', sans-serif; font-style: normal;">${line}</div>`).join('')}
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
    <p style="font-size: 110x; color: #666; margin-top: 10px; padding-left: 10px; margin-bottom: 0; font-family: 'Roboto', sans-serif; font-style: normal;">
      ${data.parameters.text_data.description}
    </p>` : ''}
  `;
}

/**
 * Download signature as standalone HTML file
 */
async function downloadSignatureAsHTML() {
  if (!window.signatureData) {
    showError('No signature data available. Please wait for data to load.');
    return;
  }
  
  // Prevent multiple downloads by disabling the button
  const downloadBtn = document.getElementById("download-signature-btn");
  if (downloadBtn.disabled) {
    return; // Already processing
  }
  
  try {
    // Disable button and show loading state
    downloadBtn.disabled = true;
    downloadBtn.innerHTML = '<span class="ms-Button-label"><i class="fas fa-spinner fa-spin me-1"></i>Generating...</span>';
    
    // Generate the signature HTML
    const signatureHtml = await generateSignatureHtml(window.signatureData);
    
    // Create complete HTML document with embedded resources
    const completeHtml = await generateCompleteHTMLDocument(signatureHtml, window.signatureData);
    
    // Create blob and download
    const blob = new Blob([completeHtml], { type: 'text/html' });
    const url = URL.createObjectURL(blob);
    
    // Create download link
    const downloadLink = document.createElement('a');
    downloadLink.href = url;
    downloadLink.download = `signature_${window.signatureData.name.replace(/\s+/g, '_')}_${new Date().toISOString().slice(0, 10)}.html`;
    
    // Trigger download
    document.body.appendChild(downloadLink);
    downloadLink.click();
    document.body.removeChild(downloadLink);
    
    // Clean up
    URL.revokeObjectURL(url);
    
    showSuccess('Signature HTML file downloaded successfully!');
    
  } catch (error) {
    console.error('Error downloading signature:', error);
    showError('Failed to download signature. Please try again.');
  } finally {
    // Re-enable button and restore original text
    downloadBtn.disabled = false;
    downloadBtn.innerHTML = '<span class="ms-Button-label"><i class="fas fa-download me-1"></i>Download HTML</span>';
  }
}

/**
 * Generate complete HTML document with embedded resources
 */
async function generateCompleteHTMLDocument(signatureHtml, data) {
  // Get all the fonts and CSS needed
  const robotoFontCSS = `
    @import url('https://fonts.googleapis.com/css2?family=Roboto:wght@300;400;500;600;700&display=swap');
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
  `;
  
  // Basic CSS for proper rendering
  const baseCSS = `
    * {
      margin: 0;
      padding: 0;
      box-sizing: border-box;
    }
    body {
      font-family: 'Roboto', 'Inter', sans-serif;
      line-height: 1.4;
      color: #333;
      background-color: #f5f5f5;
      padding: 20px;
    }
    .signature-container {
      max-width: 400px;
      margin: 0 auto;
      background: white;
      border-radius: 8px;
      overflow: hidden;
      box-shadow: 0 4px 20px rgba(0,0,0,0.1);
    }
    .header-info {
      background: #f8f9fa;
      padding: 15px;
      border-bottom: 1px solid #e9ecef;
      text-align: center;
    }
    .header-info h2 {
      color: #495057;
      font-size: 18px;
      margin-bottom: 5px;
    }
    .header-info p {
      color: #6c757d;
      font-size: 14px;
    }
    .signature-wrapper {
      background: white;
    }
  `;
  
  // Generate user info for header
  const userName = data.name || 'User';
  const userNameAr = data.name_ar || '';
  const company = data.company || 'Company';
  
  return `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${userName} - Email Signature</title>
    <style>
        ${robotoFontCSS}
        ${baseCSS}
    </style>
</head>
<body>
    <br><br><br><br><br><br>
    <div class="signature-container">
        <div class="signature-wrapper">
            ${signatureHtml}
        </div>
    </div>
    
    <script>
        // Add click handlers for links
        document.addEventListener('DOMContentLoaded', function() {
            // Handle social media links
            const socialLinks = document.querySelectorAll('a[href^="http"]');
            socialLinks.forEach(link => {
                link.addEventListener('click', function(e) {
                    e.preventDefault();
                    window.open(this.href, '_blank');
                });
            });
            
            // Handle email links
            const emailLinks = document.querySelectorAll('a[href^="mailto:"]');
            emailLinks.forEach(link => {
                link.addEventListener('click', function(e) {
                    // Allow default email behavior
                    console.log('Opening email client for:', this.href);
                });
            });
            
            console.log('Email signature loaded successfully!');
            console.log('Signature contains:', {
                socialLinks: socialLinks.length,
                emailLinks: emailLinks.length,
                qrCodes: document.querySelectorAll('img[alt="QR Code"]').length
            });
        });
    </script>
</body>
</html>`;
}

/**
 * UI Helper Functions
 */
function showLoadingSpinner(show) {
  document.getElementById("loading-spinner").classList.toggle("d-none", !show);
}

function showSignatureCard() {
  document.getElementById("signature-card").classList.remove("d-none");
}

function hideSignatureCard() {
  document.getElementById("signature-card").classList.add("d-none");
}

function showError(message) {
  document.getElementById("error-text").textContent = message;
  document.getElementById("error-message").classList.remove("d-none");
}

function hideError() {
  document.getElementById("error-message").classList.add("d-none");
}

function showSuccess(message) {
  const successElement = document.getElementById("success-message");
  successElement.innerHTML = `<i class="fas fa-check-circle me-2"></i>${message}`;
  successElement.classList.remove("d-none");
  
  setTimeout(() => {
    successElement.classList.add("d-none");
  }, 3000);
}

/**
 * Show signature preview
 */
async function showSignaturePreview() {
  if (!window.signatureData) {
    showError('No signature data available for preview. Please wait for data to load.');
    return;
  }
  
  try {
    const previewHtml = await generateSignatureHtml(window.signatureData);
    document.getElementById("signature-preview-content").innerHTML = previewHtml;
    document.getElementById("signature-preview").classList.remove("d-none");
  } catch (error) {
    showError('Failed to generate preview: ' + error.message);
  }
}

/**
 * Hide signature preview
 */
function hideSignaturePreview() {
  document.getElementById("signature-preview").classList.add("d-none");
}

/**
 * Update the activation button based on current signature status
 */
async function updateActivationButton(email) {
  const insertBtn = document.getElementById("insert-signature-btn");
  if (!insertBtn) return;
  
  try {
    insertBtn.disabled = true;
    insertBtn.innerHTML = '<span class="ms-Button-label"><i class="fas fa-spinner fa-spin me-1"></i>Checking...</span>';
    
    const isActivated = await checkSignatureActivation(email);
    
    if (isActivated) {
      insertBtn.className = "ms-Button signature-btn me-2";
      insertBtn.style.backgroundColor = "#dc3545";
      insertBtn.style.borderColor = "#dc3545";
      insertBtn.style.color = "white";
      insertBtn.innerHTML = '<span class="ms-Button-label"><i class="fas fa-times me-1"></i>Deactivate Signature</span>';
    } else {
      insertBtn.className = "ms-Button signature-btn me-2";
      insertBtn.style.backgroundColor = "#28a745";
      insertBtn.style.borderColor = "#28a745";
      insertBtn.style.color = "white";
      insertBtn.innerHTML = '<span class="ms-Button-label"><i class="fas fa-check me-1"></i>Activate Signature</span>';
    }
    
    insertBtn.dataset.activated = isActivated;
    insertBtn.dataset.email = email;
    insertBtn.disabled = false;
    
  } catch (error) {
    console.error('Error updating activation button:', error);

    insertBtn.className = "ms-Button ms-Button--primary signature-btn me-2";
    insertBtn.style.backgroundColor = "";
    insertBtn.style.borderColor = "";
    insertBtn.style.color = "";
    insertBtn.innerHTML = '<span class="ms-Button-label"><i class="fas fa-exclamation-triangle me-1"></i>Check Failed</span>';
    insertBtn.disabled = false;
  }
}

/**
 * Toggle signature activation status
 */
async function toggleSignatureActivation() {
  const insertBtn = document.getElementById("insert-signature-btn");
  if (!insertBtn || insertBtn.disabled) return;
  
  try {
    // Get current state from button data
    const currentActivated = insertBtn.dataset.activated === 'true';
    const email = insertBtn.dataset.email;
    
    if (!email) {
      showError('User email not available. Please reload the add-in.');
      return;
    }
    
    // Show loading state
    insertBtn.disabled = true;
    insertBtn.innerHTML = '<span class="ms-Button-label"><i class="fas fa-spinner fa-spin me-1"></i>Updating...</span>';
    
    // Toggle the activation status
    const newValue = !currentActivated;
    const result = await updateSignatureActivation(email, newValue);
    
    if (result.success) {
      // Update button state
      await updateActivationButton(email);
      
      // Show success message
      const action = newValue ? 'activated' : 'deactivated';
      showSuccess(`Signature ${action} successfully!`);
      
      // Handle caching based on activation state
      if (newValue) {
        // Signature activated - save to cache and insert
        try {
          if (window.signatureData) {
            // Generate signature HTML
            const signatureHtml = await generateSignatureHtml(window.signatureData);
            
            // Save to cache
            const cacheResult = await saveSignatureCache(email, window.signatureData, signatureHtml);
            if (cacheResult) {
              console.log('✅ Signature cached successfully');
            } else {
              console.log('⚠️ Failed to cache signature, but proceeding with insertion');
            }
          }
          
          // Insert signature
          await insertSignature(window.signatureData.profile_link);
        } catch (cacheError) {
          console.error('Error during caching:', cacheError);
          // Still insert signature even if caching fails
          await insertSignature(window.signatureData.profile_link);
        }
      } else {
        // Signature deactivated - clear cache
        try {
          await clearSignatureCache(email);
          console.log('🗑️ Signature cache cleared');
        } catch (cacheError) {
          console.error('Error clearing cache:', cacheError);
          // Non-critical error, don't show to user
        }
      }
    } else {
      // Show error and reset button
      showError(`Failed to update signature: ${result.message}`);
      await updateActivationButton(email);
    }
    
  } catch (error) {
    console.error('Error toggling signature activation:', error);
    showError('Failed to update signature activation. Please try again.');
    
    // Try to reset button state
    const email = insertBtn.dataset.email;
    if (email) {
      await updateActivationButton(email);
    }
  }
}

/**
 * Refresh signature data by reloading from API and updating cache
 */
async function refreshSignatureData() {
  const refreshBtn = document.getElementById("refresh-signature-btn");
  const insertBtn = document.getElementById("insert-signature-btn");
  
  if (!refreshBtn || refreshBtn.disabled) return;
  
  try {
    // Check if signature is currently activated
    const isActivated = insertBtn && insertBtn.dataset.activated === 'true';
    const email = insertBtn && insertBtn.dataset.email;
    
    if (!isActivated) {
      showError('Please activate signature first before refreshing.');
      return;
    }
    
    if (!email) {
      showError('User email not available. Please reload the add-in.');
      return;
    }
    
    // Show loading state on refresh button
    refreshBtn.disabled = true;
    const originalContent = refreshBtn.innerHTML;
    refreshBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i>';
    
    // Clear existing cache to force fresh data
    await clearSignatureCache(email);
    console.log('🗑️ Cache cleared for refresh');
    
    // Reload signature data from API
    await loadSignatureData();
    
    // If signature is still activated after reload, update the cache and insert signature
    if (insertBtn.dataset.activated === 'true' && window.signatureData) {
      try {
        // Generate fresh signature HTML
        const signatureHtml = await generateSignatureHtml(window.signatureData);
        
        // Save fresh data to cache
        const cacheResult = await saveSignatureCache(email, window.signatureData, signatureHtml);
        if (cacheResult) {
          console.log('✅ Fresh signature data cached successfully');
        } else {
          console.log('⚠️ Failed to cache refreshed signature data');
        }
        
        // Insert the refreshed signature automatically
        await insertSignature(window.signatureData.profile_link);
        showSuccess('Signature data refreshed and inserted successfully!');
        
      } catch (cacheError) {
        console.error('Error caching or inserting refreshed data:', cacheError);
        // Still try to insert signature even if caching fails
        try {
          await insertSignature(window.signatureData.profile_link);
          showSuccess('Signature refreshed and inserted (caching failed).');
        } catch (insertError) {
          console.error('Error inserting signature:', insertError);
          showError('Signature refreshed but insertion failed.');
        }
      }
    }
    
  } catch (error) {
    console.error('Error refreshing signature data:', error);
    showError(`Failed to refresh signature data: ${error.message}`);
  } finally {
    // Restore button state
    if (refreshBtn) {
      refreshBtn.disabled = false;
      refreshBtn.innerHTML = '<i class="fas fa-sync-alt"></i>';
    }
  }
}
