/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, getProfileID, getUserData, getUserParameters, getImageAsBase64, getContactIconsBase64, getSocialIconsBase64 */

let signatureData = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    console.log('Office is ready');
    console.log('QRCode library available:', typeof QRCode !== 'undefined');
    console.log('qrcode-generator library available:', typeof qrcode !== 'undefined');
    
    // Fetch current user email
    let email = '';
try {
      Office.context.mailbox.getUserIdentityTokenAsync((result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          // Parse the token to get user info
          const token = result.value;
          console.log('User identity token:', token);
          
          // For Outlook, we can also try to get the user's email directly
          if (Office.context.mailbox.userProfile && Office.context.mailbox.userProfile.emailAddress) {
            email = Office.context.mailbox.userProfile.emailAddress;
            console.log('Current user email:', email);
          } else {
            console.log('User email not available through userProfile');
          }
        } else {
          console.error('Failed to get user identity token:', result.error);
        }
      });
      
      // Alternative method to get email
      if (Office.context.mailbox.userProfile && Office.context.mailbox.userProfile.emailAddress) {
        email = Office.context.mailbox.userProfile.emailAddress;
        console.log('Current user email (direct access):', email);
      }
    } catch (error) {
      console.error('Error fetching user email:', error);
    }
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "block";
    
    setTimeout(() => {
      console.log('After timeout - QRCode library:', typeof QRCode !== 'undefined');
      console.log('After timeout - qrcode-generator library:', typeof qrcode !== 'undefined');
      loadSignatureData();
    }, 1000);
    
    // Set up event listeners
    document.getElementById("insert-signature-btn").addEventListener("click", insertSignature);
    document.getElementById("preview-signature-btn").addEventListener("click", showSignaturePreview);
    document.getElementById("close-preview-btn").addEventListener("click", hideSignaturePreview);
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
    const profile_link = await getProfileID('Fredj.fedha@gmail.com');
    if (!profile_link) {
      throw new Error('Failed to get profile ID');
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

    await populateSignatureCard(userData);
    showSignatureCard();
    
  } catch (error) {
    console.error('Error loading signature data:', error);
    showError(`Failed to load signature data: ${error.message}`);
  } finally {
    showLoadingSpinner(false);
  }
}

/**
 * Populate the signature card with real API data
 */
async function populateSignatureCard(data) {
  document.getElementById("user-name").textContent = data.user_name || "N/A";
  document.getElementById("user-title").textContent = (data.job_title || "N/A");
  document.getElementById("user-company").textContent = "at " + (data.company_name || "Rabt Technologies");
  
  const emailElement = document.getElementById("user-email");
  if (data.email) {
    emailElement.textContent = data.email;
    emailElement.href = "mailto:" + data.email;
  }
  
  const websiteElement = document.getElementById("user-website");
  if (data.website) {
    websiteElement.textContent = data.website;
    websiteElement.href = "https://" + data.website;
  }
  
  const phoneElement = document.getElementById("user-phone");
  if (data.phone) {
    phoneElement.textContent = data.phone;
  }
  
  const addressElement = document.getElementById("user-address");
  if (data.user_address) {
    addressElement.textContent = data.user_address;
  } else {
    addressElement.textContent = "Address not available";
  }
  
  if (data.profilepicture) {
    document.getElementById("user-avatar").src = data.profilepicture;
  } else {
    document.getElementById("user-avatar").src = "../../assets/profile.png";
  }
  
  if (data.company_bg_image) {
    document.getElementById("company-bg-image").src = data.company_bg_image;
  }
  
  // Update social media links
  const socialLinks = {
    'facebook-link': data.facebook,
    'instagram-link': data.instagram,
    'twitter-link': data.twitter,
    'linkedin-link': data.user_linkedin || data.linkedin,
    'behance-link': data.behance,
    'dribble-link': data.dribble,
    'whatsapp-link': data.whatsapp,
    'tiktok-link': data.tiktok
  };
  
  Object.keys(socialLinks).forEach(linkId => {
    const linkElement = document.getElementById(linkId);
    if (socialLinks[linkId] && socialLinks[linkId] !== "") {
      linkElement.style.opacity = "1";
      linkElement.style.cursor = "pointer";
      linkElement.onclick = () => window.open(socialLinks[linkId], '_blank');
    } else {
      linkElement.style.opacity = "0.3";
      linkElement.style.cursor = "not-allowed";
      linkElement.onclick = null;
    }
  });
  
  // Store the data globally for signature generation 
  window.signatureData = {
    // Display fields
    name: data.user_name || "N/A",
    title: data.job_title || "N/A", 
    company: data.company_name || "Rabt Technologies",
    email: data.email || "N/A",
    phone: data.phone || "N/A",
    website: data.website || "N/A",
    address: data.user_address || "N/A",
    avatar: document.getElementById("user-avatar").src,
    company_bg_image: data.company_bg_image || "",
    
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
    }
  };
  
  // Generate and display QR code in the task pane
  await updateQRCodeDisplay(data);
  
  console.log("API Data:", data);
  console.log("Mapped Signature Data:", window.signatureData);
}

/**
 * Update QR code display in the task pane
 */
async function updateQRCodeDisplay(data) {
  try {
    let qrUrl = "";
    if (data.website && data.website !== "N/A") {
      qrUrl = `https://${data.website}`;
    }
    else if (data.email && data.email !== "N/A") {
      qrUrl = `mailto:${data.email}`;
    } else {
      qrUrl = "https://www.linkedin.com/";
    }
    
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
    try {
      const fallbackQR = await generateQRCode("https://www.linkedin.com/", 70);
      if (fallbackQR) {
        const qrCodeImg = document.getElementById("qr-code-img");
        if (qrCodeImg) {
          qrCodeImg.src = fallbackQR;
        }
      }
    } catch (fallbackError) {
      console.error('Error generating fallback QR code:', fallbackError);
    }
  }
}

/**
 * Insert signature into email body
 */
async function insertSignature() {
  if (!window.signatureData) {
    showError('No signature data available. Please wait for data to load.');
    return;
  }
  
  try {
    const signatureHtml = await generateSignatureHtml(window.signatureData);
    
    await Office.context.mailbox.item.body.setSelectedDataAsync(
      signatureHtml,
      { coercionType: Office.CoercionType.Html },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          showSuccess('Signature inserted successfully!');
        } else {
          showError('Failed to insert signature: ' + result.error.message);
        }
      }
    );
  } catch (error) {
    console.error('Error inserting signature:', error);
    showError('Failed to insert signature. Please try again.');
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
  let qrUrl = "";
  if (data.website && data.website !== "N/A") {
    qrUrl = `https://${data.website}`;
  } else if (data.apiData && data.apiData.appstore && data.apiData.appstore[0]) {
    qrUrl = data.apiData.appstore[0];
  } else if (data.email && data.email !== "N/A") {
    qrUrl = `mailto:${data.email}`;
  } else {
    qrUrl = "https://www.linkedin.com/";
  }
  
  const qrCodeDataURL = await generateQRCode(qrUrl, 75);
  
  console.log("QR URL for signature:", qrUrl);
  console.log("Generated QR code:", qrCodeDataURL ? "Success" : "Failed");
  
  const iconBase64 = await getSocialIconsBase64();
  
  const contactBase64 = await getContactIconsBase64();
  
  // Build social icons HTML with base64 images - each in a small card
  const socialIcons = [];
  if (iconBase64.facebook) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.facebook}" style="text-decoration: none;"><img src="${iconBase64.facebook}" alt="Facebook" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  if (iconBase64.instagram) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.instagram}" style="text-decoration: none;"><img src="${iconBase64.instagram}" alt="Instagram" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  if (iconBase64.twitter) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.twitter}" style="text-decoration: none;"><img src="${iconBase64.twitter}" alt="Twitter" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  if (iconBase64.whatsapp) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.whatsapp}" style="text-decoration: none;"><img src="${iconBase64.whatsapp}" alt="WhatsApp" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  if (iconBase64.linkedin) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.linkedin}" style="text-decoration: none;"><img src="${iconBase64.linkedin}" alt="LinkedIn" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  if (iconBase64.behance) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.behance}" style="text-decoration: none;"><img src="${iconBase64.behance}" alt="Behance" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  if (iconBase64.dribbble) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.dribble}" style="text-decoration: none;"><img src="${iconBase64.dribbble}" alt="Dribbble" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  if (iconBase64.tiktok) {
    socialIcons.push(`<div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 8px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin: 2px; vertical-align: top;">
                  <a href="${data.socialLinks.tiktok}" style="text-decoration: none;"><img src="${iconBase64.tiktok}" alt="TikTok" style="width: 20px; height: 20px; display: block;"></a></div>`);
  }
  
  return `
    <table style="font-family: Arial, sans-serif; width: 320px; border-collapse: collapse; border: 1px solid #eee; box-shadow: 0 2px 10px rgba(0,0,0,0.1); border-radius: 8px; overflow: hidden;">
      <tr>
        <td style="padding: 0; text-align: center;">
          <img src="${data.company_bg_image || 'https://your-domain.com/assets/banner.png'}" alt="Banner" style="width: 100%; height: 80px; object-fit: cover; display: block; border-top-left-radius: 8px; border-top-right-radius: 8px;">
        </td>
      </tr>
      <tr>
        <td style="padding: 15px;">
          <table style="width: 100%; border-collapse: collapse;">
            <tr>
              <!-- Profile Photo -->
              <td style="width: 80px; text-align: left;">
                <img src="${data.avatar}" alt="Profile" style="border-radius: 50%; width: 80px; height: 80px;">
              </td>
              <!-- QR Code -->
              <td style="text-align: right;"> 
                <div style="background-color: #f8f9fa; border: 1px solid #dee2e6; border-radius: 8px; padding: 12px; display: inline-block; text-align: center; box-shadow: 0 2px 4px rgba(0,0,0,0.05); min-width: max-content; width: auto;">
                  <img src="${qrCodeDataURL}" alt="QR Code" style="width: 60px; height: 60px;">
                  <div style="font-size: 11px; color: #6c757d; margin-top: 6px; white-space: nowrap; line-height: 1.2; font-weight: 500;">Let's Connect</div>
                </div>       
              </td>
            </tr>
          </table>
          <table style="width: 100%; border-collapse: collapse;">
            <tr>
              <!-- Name and Title -->
              <td style="padding-left: 10px;">
                <p style="margin: 0; font-weight: bold; font-size: 16px; color: #333;">
                  ${data.name}
                </p>
                <p style="margin: 2px 0; font-size: 14px;">${data.title}</p>
                <p style="margin: 0; font-size: 14px;">at ${data.company}</p>
              </td>
            </tr>
          </table>
          
          <!-- Contact Info -->
          <table style="width: 100%; margin-top: 10px;">
            <tr>
              <td style="font-size: 14px; padding-left: 10px;">   
                <img src="${contactBase64.email}" alt="Email" style="width: 16px; height: 16px; vertical-align: middle; margin-right: 5px;"> <a href="mailto:${data.email}" style="color: #555; text-decoration: none;">${data.email}</a><br>
                <img src="${contactBase64.website}" alt="Website" style="width: 16px; height: 16px; vertical-align: middle; margin-right: 5px;"> <a href="https://${data.website}" target="_blank" style="color: #555; text-decoration: none;">${data.website}</a><br>
                <img src="${contactBase64.phone}" alt="Phone" style="width: 16px; height: 16px; vertical-align: middle; margin-right: 5px;"> <span style="color: #555;">${data.phone}</span><br>      
                <img src="${contactBase64.location}" alt="Location" style="width: 16px; height: 16px; vertical-align: middle; margin-right: 5px;"> <span style="color: #555;">${data.address}</span>
              </td>
            </tr>
          </table>

          <!-- Social Icons -->
          <table style="margin: 10px 0; text-align: left;" align="left">
            <tr>
              <td style="text-align: left; padding-left: 10px;">
                ${socialIcons.join('')}
              </td>
            </tr>
          </table>

          <!-- Footer Text -->
          <p style="font-size: 12px; color: #666; margin-top: 10px; padding-left: 10px;">
            Professional email signature powered by Rabt Digital
          </p>
        </td>
      </tr>
    </table>
  `;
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
