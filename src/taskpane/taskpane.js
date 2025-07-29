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
  document.getElementById("user-title").textContent = data.job_title || "N/A";
  document.getElementById("user-company").textContent = data.company_name || "Rabt Technologies";
  document.getElementById("user-email").innerHTML = `<i class="fas fa-envelope text-primary me-2"></i>${data.email || "N/A"}`;
  document.getElementById("user-phone").innerHTML = `<i class="fas fa-phone text-primary me-2"></i>${data.phone || "N/A"}`;
  document.getElementById("user-website").innerHTML = `<i class="fas fa-globe text-primary me-2"></i>${data.website || "N/A"}`;
  
  // Set profile picture
  if (data.profilepicture) {
    document.getElementById("user-avatar").src = data.profilepicture;
  } else {
    // Default avatar placeholder
    const userName = data.user_name || "User";
    document.getElementById("user-avatar").src = `https://via.placeholder.com/80x80/007bff/ffffff?text=${encodeURIComponent(userName.charAt(0))}`;
  }
  
  // Update social links if available
  if (data.user_linkedin || data.linkedin) {
    document.getElementById("linkedin-link").href = data.user_linkedin || data.linkedin;
  } else {
    document.getElementById("linkedin-link").href = "#";
    document.getElementById("linkedin-link").style.opacity = "0.5";
  }
  
  if (data.twitter) {
    document.getElementById("twitter-link").href = data.twitter;
  } else {
    document.getElementById("twitter-link").href = "#";
    document.getElementById("twitter-link").style.opacity = "0.5";
  }
  
  // Store the data globally for signature generation
  window.signatureData = {
    name: data.user_name || "N/A",
    title: data.job_title || "N/A", 
    company: data.company_name || "Rabt Technologies",
    email: data.email || "N/A",
    phone: data.phone || "N/A",
    website: data.website || "N/A",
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
 * Generate HTML signature from data (Email-compatible with inline styles)
 */
function generateSignatureHtml(data) {
  return `
    <div style="font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; font-size: 14px; line-height: 1.6; color: #333; max-width: 500px; border-left: 4px solid #007bff; padding-left: 15px; margin: 20px 0;">
      <table cellpadding="0" cellspacing="0" border="0" style="border-collapse: collapse; width: 100%;">
        <tr>
          <td valign="top" style="padding-right: 20px; width: 100px;">
            <img src="${data.avatar}" alt="${data.name}" style="width: 80px; height: 80px; border-radius: 50%; border: 3px solid #007bff; display: block;">
          </td>
          <td valign="top" style="padding-top: 5px;">
            <div style="margin-bottom: 8px;">
              <strong style="font-size: 18px; color: #007bff; font-weight: 600; display: block;">${data.name}</strong>
            </div>
            <div style="color: #666; margin-bottom: 4px; font-size: 14px; font-style: italic;">${data.title}</div>
            <div style="color: #333; margin-bottom: 12px; font-weight: 500;">${data.company}</div>
            
            <div style="margin-bottom: 6px; font-size: 13px;">
              <span style="color: #007bff; font-weight: bold;">✉</span> 
              <a href="mailto:${data.email}" style="color: #007bff; text-decoration: none; margin-left: 8px;">${data.email}</a>
            </div>
            <div style="margin-bottom: 6px; font-size: 13px;">
              <span style="color: #007bff; font-weight: bold;">📞</span> 
              <span style="color: #333; margin-left: 8px;">${data.phone}</span>
            </div>
            <div style="margin-bottom: 12px; font-size: 13px;">
              <span style="color: #007bff; font-weight: bold;">🌐</span> 
              <a href="http://${data.website}" style="color: #007bff; text-decoration: none; margin-left: 8px;">${data.website}</a>
            </div>
            
            <div style="border-top: 1px solid #e0e0e0; padding-top: 10px; margin-top: 12px;">
              <span style="font-size: 12px; color: #666; margin-right: 15px;">Connect with me:</span>
              <a href="${data.socialLinks.linkedin}" style="display: inline-block; background-color: #0077b5; color: white; padding: 4px 8px; text-decoration: none; font-size: 11px; border-radius: 3px; margin-right: 8px;">LinkedIn</a>
              <a href="${data.socialLinks.twitter}" style="display: inline-block; background-color: #1da1f2; color: white; padding: 4px 8px; text-decoration: none; font-size: 11px; border-radius: 3px;">Twitter</a>
            </div>
          </td>
        </tr>
      </table>
      
      <div style="margin-top: 15px; padding-top: 10px; border-top: 2px solid #f0f0f0; font-size: 11px; color: #999; font-style: italic;">
        This email signature was generated by Rabt Signature
      </div>
    </div>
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
