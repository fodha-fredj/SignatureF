/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office */

// Import Bootstrap CSS and JS (if using npm-installed version)
// import 'bootstrap/dist/css/bootstrap.min.css';
// import 'bootstrap/dist/js/bootstrap.bundle.min.js';

let signatureData = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "block";
    
    // Load signature data when the add-in initializes
    loadSignatureData();
    
    // Set up event listeners
    document.getElementById("insert-signature-btn").addEventListener("click", insertSignature);
    document.getElementById("preview-signature-btn").addEventListener("click", showSignaturePreview);
    document.getElementById("close-preview-btn").addEventListener("click", hideSignaturePreview);
  }
});

/**
 * Fetch signature data from API (equivalent to your C# code)
 */
async function loadSignatureData() {
  try {
    showLoadingSpinner(true);
    hideError();
    hideSignatureCard();
    
    // Step 1: POST request to get profile ID (equivalent to your C# POST request)
    const profileData = await getProfileID('info@darkin.co');
    if (!profileData) {
      throw new Error('Failed to get profile ID');
    }
    
    console.log(`Profile Link: ${profileData}`);
    
    // Step 2: GET request to fetch user data (equivalent to your C# GET request)
    const userData = await getUserData(profileData);
    if (!userData) {
      throw new Error('Failed to get user data');
    }
    
    // Populate the card with real API data
    populateSignatureCard(userData);
    showSignatureCard();
    
  } catch (error) {
    console.error('Error loading signature data:', error);
    showError(`Failed to load signature data: ${error.message}`);
  } finally {
    showLoadingSpinner(false);
  }
}

/**
 * POST request to get profile ID (JavaScript equivalent of your C# HttpClient POST)
 */
async function getProfileID(email) {
  try {
    const formData = new FormData();
    formData.append('email', email);
    
    const response = await fetch('https://rabt.digital/wp-json/wp_email/v1/get_name/', {
      method: 'POST',
      headers: {
        'Cookie': 'lslb_backend=802e0484'
      },
      body: formData
    });
    
    if (response.ok) {
      const jsonResponse = await response.json();
      // Extract profile_link from response (same as your C# result.data.profile_link)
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

/**
 * GET request to fetch user data (JavaScript equivalent of your C# HttpClient GET)
 */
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
      // Extract user data from response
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

/**
 * Populate the signature card with real API data
 */
function populateSignatureCard(data) {
  // Map API data to HTML elements using the correct field names from your API response
  document.getElementById("user-name").textContent = data.user_name || "N/A";
  document.getElementById("user-title").textContent = (data.job_title || "N/A");
  document.getElementById("user-company").textContent = "at " + (data.company_name || "Rabt Technologies");
  
  // Update contact information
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
  
  // Set address if available
  const addressElement = document.getElementById("user-address");
  if (data.user_address) {
    addressElement.textContent = data.user_address;
  } else {
    addressElement.textContent = "Address not available";
  }
  
  // Set profile picture
  if (data.profilepicture) {
    document.getElementById("user-avatar").src = data.profilepicture;
  } else {
    // Keep default profile image
    document.getElementById("user-avatar").src = "../../assets/profile.png";
  }
  
  // Set company background image
  if (data.company_bg_image) {
    document.getElementById("company-bg-image").src = data.company_bg_image;
  }
  
  // Update social media links
  const socialLinks = {
    'facebook-link': data.facebook,
    'twitter-link': data.twitter,
    'linkedin-link': data.user_linkedin || data.linkedin,
    'behance-link': data.behance,
    'dribble-link': data.dribble,
    'whatsapp-link': data.whatsapp,
    'tiktok-link': data.tiktok
  };
  
  // Update each social link
  Object.keys(socialLinks).forEach(linkId => {
    const linkElement = document.getElementById(linkId);
    if (socialLinks[linkId] && socialLinks[linkId] !== "") {
      linkElement.href = socialLinks[linkId];
      linkElement.style.opacity = "1";
    } else {
      linkElement.href = "#";
      linkElement.style.opacity = "0.3";
    }
  });
  
  // Store the data globally for signature generation
  window.signatureData = {
    name: data.user_name || "N/A",
    title: data.job_title || "N/A", 
    company: data.company_name || "Rabt Technologies",
    email: data.email || "N/A",
    phone: data.phone || "N/A",
    website: data.website || "N/A",
    address: data.user_address || "N/A",
    avatar: document.getElementById("user-avatar").src,
    company_bg_image: data.company_bg_image || "",
    socialLinks: {
      linkedin: data.user_linkedin || data.linkedin || "",
      twitter: data.twitter || "",
      facebook: data.facebook || "",
      behance: data.behance || "",
      dribble: data.dribble || "",
      reddit: data.reddit || "",
      whatsapp: data.whatsapp || "",
      youtube: data.youtube || "",
      snapchat: data.snapchat || "",
      tiktok: data.tiktok || ""
    }
  };
  
  console.log("API Data:", data);
  console.log("Mapped Signature Data:", window.signatureData);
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
    const signatureHtml = generateSignatureHtml(window.signatureData);
    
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
 * Generate QR Code as base64 data URL
 */
async function generateQRCode(url, size = 70) {
  try {
    const qrCodeDataURL = await QRCode.toDataURL(url, {
      width: size,
      height: size,
      margin: 1,
      color: {
        dark: '#000000',
        light: '#FFFFFF'
      }
    });
    return qrCodeDataURL;
  } catch (error) {
    console.error('Error generating QR code:', error);
    return null;
  }
}

/**
 * Generate HTML signature from data (Email-compatible with inline styles, matching the new design)
 */
function generateSignatureHtml(data) {
  // Build social icons HTML
  const socialIcons = [];
  if (data.socialLinks.facebook) socialIcons.push(`<a href="${data.socialLinks.facebook}"><img src="https://your-domain.com/assets/facebook.png" alt="Facebook" style="width: 24px; margin: 3px;"></a>`);
  if (data.socialLinks.twitter) socialIcons.push(`<a href="${data.socialLinks.twitter}"><img src="https://your-domain.com/assets/twitter.png" alt="Twitter" style="width: 24px; margin: 3px;"></a>`);
  if (data.socialLinks.linkedin) socialIcons.push(`<a href="${data.socialLinks.linkedin}"><img src="https://your-domain.com/assets/linkedin.png" alt="LinkedIn" style="width: 24px; margin: 3px;"></a>`);
  if (data.socialLinks.behance) socialIcons.push(`<a href="${data.socialLinks.behance}"><img src="https://your-domain.com/assets/behance.png" alt="Behance" style="width: 24px; margin: 3px;"></a>`);
  if (data.socialLinks.whatsapp) socialIcons.push(`<a href="${data.socialLinks.whatsapp}"><img src="https://your-domain.com/assets/whatsapp.png" alt="WhatsApp" style="width: 24px; margin: 3px;"></a>`);
  
  return `
    <table style="font-family: Arial, sans-serif; width: 320px; border-collapse: collapse; border: 1px solid #eee; box-shadow: 0 2px 10px rgba(0,0,0,0.1); border-radius: 8px; overflow: hidden;">
      <tr>
        <td style="padding: 0; text-align: center;">
          <img src="${data.company_bg_image || 'https://your-domain.com/assets/banner.png'}" alt="Banner" style="width: 100%; height: 60px; object-fit: cover; display: block; border-top-left-radius: 8px; border-top-right-radius: 8px;">
        </td>
      </tr>
      <tr>
        <td style="padding: 15px;">
          <table style="width: 100%; border-collapse: collapse;">
            <tr>
              <!-- Profile Photo -->
              <td style="width: 80px; text-align: left;">
                <img src="${data.avatar}" alt="Profile" style="border-radius: 50%; width: 60px; height: 60px;">
              </td>
              <!-- QR Code -->
              <td style="text-align: right;"> 
                <img src="https://your-domain.com/assets/Vector.jpg" alt="QR Code" style="width: 70px;">  
                <div style="font-size: 11px; color: #4CAF50;">Lets Connect</div>        
              </td>
            </tr>
          </table>
          <table style="width: 100%; border-collapse: collapse;">
            <tr>
              <!-- Name and Title -->
              <td style="padding-left: 10px;">
                <p style="margin: 0; font-weight: bold; font-size: 16px; color: #2ecc71;">
                  ${data.name}
                </p>
                <p style="margin: 2px 0; font-size: 14px;">${data.title}</p>
                <p style="margin: 0; font-size: 14px;">at ${data.company}</p>
              </td>
            </tr>
          </table>
          <!-- Social Icons -->
          <table style="margin: 10px auto; text-align: center;" align="left">
            <tr>
              <td>
                ${socialIcons.join('')}
              </td>
            </tr>
          </table>

          <!-- Contact Info -->
          <table style="width: 100%; margin-top: 10px;">
            <tr>
              <td style="font-size: 14px;">   
                <img src="https://your-domain.com/assets/_1.png" alt="mail" style="width: 13px; margin: 3px;"> <a href="mailto:${data.email}" style="color: #333;">${data.email}</a><br>
                <img src="https://your-domain.com/assets/Layer_1.png" alt="website" style="width: 13px; margin: 3px;"> <a href="https://${data.website}" target="_blank" style="color: #333;">${data.website}</a><br>
                <img src="https://your-domain.com/assets/_1-1.png" alt="phone" style="width: 13px; margin: 3px;"> ${data.phone}<br>      
                <img src="https://your-domain.com/assets/Layer_1-1.png" alt="location" style="width: 13px; margin: 3px;"> ${data.address}
              </td>
            </tr>
          </table>

          <!-- Footer Text -->
          <p style="font-size: 12px; color: #666; margin-top: 10px;">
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
  
  // Hide success message after 3 seconds
  setTimeout(() => {
    successElement.classList.add("d-none");
  }, 3000);
}

/**
 * Show signature preview
 */
function showSignaturePreview() {
  if (!window.signatureData) {
    showError('No signature data available for preview. Please wait for data to load.');
    return;
  }
  
  const previewHtml = generateSignatureHtml(window.signatureData);
  document.getElementById("signature-preview-content").innerHTML = previewHtml;
  document.getElementById("signature-preview").classList.remove("d-none");
}

/**
 * Hide signature preview
 */
function hideSignaturePreview() {
  document.getElementById("signature-preview").classList.add("d-none");
}
