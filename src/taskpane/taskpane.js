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
    console.log('Office is ready');
    console.log('QRCode library available:', typeof QRCode !== 'undefined');
    console.log('qrcode-generator library available:', typeof qrcode !== 'undefined');
    
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "block";
    
    // Wait a bit for all libraries to load, then load signature data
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
async function populateSignatureCard(data) {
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
    'instagram-link': data.instagram,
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
      // Make the card clickable and functional
      linkElement.style.opacity = "1";
      linkElement.style.cursor = "pointer";
      linkElement.onclick = () => window.open(socialLinks[linkId], '_blank');
    } else {
      // Disable inactive social links
      linkElement.style.opacity = "0.3";
      linkElement.style.cursor = "not-allowed";
      linkElement.onclick = null;
    }
  });
  
  // Store the data globally for signature generation - including ALL API fields
  window.signatureData = {
    // Display fields (used in signature)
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
    
    // Complete API response data (stored for future use)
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
    // Use the same QR URL logic as the signature generation
    let qrUrl = "";
    if (data.website && data.website !== "N/A") {
      qrUrl = `https://${data.website}`;
    }
    else if (data.email && data.email !== "N/A") {
      qrUrl = `mailto:${data.email}`;
    } else {
      // Default fallback to a generic LinkedIn profile page
      qrUrl = "https://www.linkedin.com/";
    }
    
    const qrCodeDataURL = await generateQRCode(qrUrl, 70);
    
    console.log("QR URL for task pane:", qrUrl);
    console.log("Generated QR code for task pane:", qrCodeDataURL ? "Success" : "Failed");
    
    if (qrCodeDataURL) {
      // Update the specific QR code image in the task pane
      const qrCodeImg = document.getElementById("qr-code-img");
      console.log("QR code element found:", qrCodeImg ? "Yes" : "No");
      if (qrCodeImg) {
        qrCodeImg.src = qrCodeDataURL;
        console.log("QR code src updated");
      }
    }
  } catch (error) {
    console.error('Error updating QR code display:', error);
    // Fallback: Generate a default LinkedIn QR code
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
    
    // Method 1: Try the main QRCode library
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
    
    // Method 2: Try qrcode-generator library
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
    
    // Method 3: Use Google Charts API as fallback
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
    
    // Method 4: Create a simple placeholder image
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
 * Convert local asset image to base64 data URL
 */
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

/**
 * Get base64 encoded contact icons
 */
async function getContactIconsBase64() {
  const iconPaths = {
    email: '../../assets/_1.png',
    phone: '../../assets/_1-1.png',
    website: '../../assets/Layer_1.png',
    location: '../../assets/Layer_1-1.png'
  };

  const base64Icons = {};
  
  for (const [contact, path] of Object.entries(iconPaths)) {
    const base64 = await getImageAsBase64(path);
    if (base64) {
      base64Icons[contact] = base64;
    } else {
      // Fallback to black/gray styled icons if image fails to load
      const iconSvgs = {
        email: `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="#333"><path d="M2 3.5A1.5 1.5 0 013.5 2h9A1.5 1.5 0 0114 3.5v9a1.5 1.5 0 01-1.5 1.5h-9A1.5 1.5 0 012 12.5v-9zm1.5-.5a.5.5 0 00-.5.5v.793l5.146 3.292a.5.5 0 00.708 0L13 4.293V3.5a.5.5 0 00-.5-.5h-9z"/></svg>`,
        phone: `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="#333"><path d="M3.654 1.328a.678.678 0 00-1.015-.063L1.605 2.3c-.483.484-.661 1.169-.45 1.77a17.568 17.568 0 004.168 6.608 17.569 17.569 0 006.608 4.168c.601.211 1.286.033 1.77-.45l1.034-1.034a.678.678 0 00-.063-1.015l-2.307-1.794a.678.678 0 00-.58-.122L9.98 10.93a.678.678 0 01-.78-.42l-.72-1.44a.678.678 0 01.42-.78l.498-.124a.678.678 0 00.122-.58L7.726 5.279a.678.678 0 00-1.015-.063L5.677 6.25a.678.678 0 01-.78-.42z"/></svg>`,
        website: `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="#333"><path d="M8 0C3.58 0 0 3.58 0 8s3.58 8 8 8 8-3.58 8-8-3.58-8-8-8zM5.53 7l.72-2.16A6.014 6.014 0 018 4.5c.65 0 1.28.1 1.87.24L10.47 7H5.53zM4.5 8l.72 2.16c-.28.65-.43 1.36-.43 2.1 0 .13.01.26.02.39A6.015 6.015 0 012 8h2.5zm3.5 6.5c-1.74 0-3.28-.71-4.4-1.85.01-.13.02-.26.02-.39 0-.74.15-1.45.43-2.1L5.53 9h4.94l1.48 1.16c.28.65.43 1.36.43 2.1 0 .13-.01.26-.02.39A5.985 5.985 0 018 14.5z"/></svg>`,
        location: `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="#333"><path d="M8 16s6-5.686 6-10A6 6 0 002 6c0 4.314 6 10 6 10zm0-7a3 3 0 110-6 3 3 0 010 6z"/></svg>`
      };
      base64Icons[contact] = `data:image/svg+xml;base64,${btoa(iconSvgs[contact])}`;
    }
  }
  
  return base64Icons;
}

/**
 * Get base64 encoded social media icons
 */
async function getSocialIconsBase64() {
  const iconPaths = {
    facebook: '../../assets/facebook.png',
    instagram: '../../assets/instagram.png',
    twitter: '../../assets/twitter.png',
    whatsapp: '../../assets/whatsapp.png',
    linkedin: '../../assets/linkedin.png',
    behance: '../../assets/behance.png',
    dribbble: '../../assets/dribbble.png',
    tiktok: '../../assets/tiktok.png'
  };

  const base64Icons = {};
  
  for (const [platform, path] of Object.entries(iconPaths)) {
    const base64 = await getImageAsBase64(path);
    if (base64) {
      base64Icons[platform] = base64;
    } else {
      // Fallback to black/gray styled icons if image fails to load
      const iconSvgs = {
        facebook: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M24 12.073c0-6.627-5.373-12-12-12s-12 5.373-12 12c0 5.99 4.388 10.954 10.125 11.854v-8.385H7.078v-3.47h3.047V9.43c0-3.007 1.792-4.669 4.533-4.669 1.312 0 2.686.235 2.686.235v2.953H15.83c-1.491 0-1.956.925-1.956 1.874v2.25h3.328l-.532 3.47h-2.796v8.385C19.612 23.027 24 18.062 24 12.073z"/></svg>`,
        instagram: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M12 2.163c3.204 0 3.584.012 4.85.07 3.252.148 4.771 1.691 4.919 4.919.058 1.265.069 1.645.069 4.849 0 3.205-.012 3.584-.069 4.849-.149 3.225-1.664 4.771-4.919 4.919-1.266.058-1.644.07-4.85.07-3.204 0-3.584-.012-4.849-.07-3.26-.149-4.771-1.699-4.919-4.92-.058-1.265-.07-1.644-.07-4.849 0-3.204.013-3.583.07-4.849.149-3.227 1.664-4.771 4.919-4.919 1.266-.057 1.645-.069 4.849-.069zm0-2.163c-3.259 0-3.667.014-4.947.072-4.358.2-6.78 2.618-6.98 6.98-.059 1.281-.073 1.689-.073 4.948 0 3.259.014 3.668.072 4.948.2 4.358 2.618 6.78 6.98 6.98 1.281.058 1.689.072 4.948.072 3.259 0 3.668-.014 4.948-.072 4.354-.2 6.782-2.618 6.979-6.98.059-1.28.073-1.689.073-4.948 0-3.259-.014-3.667-.072-4.947-.196-4.354-2.617-6.78-6.979-6.98-1.281-.059-1.69-.073-4.949-.073zm0 5.838c-3.403 0-6.162 2.759-6.162 6.162s2.759 6.163 6.162 6.163 6.162-2.759 6.162-6.163c0-3.403-2.759-6.162-6.162-6.162zm0 10.162c-2.209 0-4-1.79-4-4 0-2.209 1.791-4 4-4s4 1.791 4 4c0 2.21-1.791 4-4 4zm6.406-11.845c-.796 0-1.441.645-1.441 1.44s.645 1.44 1.441 1.44c.795 0 1.439-.645 1.439-1.44s-.644-1.44-1.439-1.44z"/></svg>`,
        twitter: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M23.953 4.57a10 10 0 01-2.825.775 4.958 4.958 0 002.163-2.723c-.951.555-2.005.959-3.127 1.184a4.92 4.92 0 00-8.384 4.482C7.69 8.095 4.067 6.13 1.64 3.162a4.822 4.822 0 00-.666 2.475c0 1.71.87 3.213 2.188 4.096a4.904 4.904 0 01-2.228-.616v.06a4.923 4.923 0 003.946 4.827 4.996 4.996 0 01-2.212.085 4.936 4.936 0 004.604 3.417 9.867 9.867 0 01-6.102 2.105c-.39 0-.779-.023-1.17-.067a13.995 13.995 0 007.557 2.209c9.053 0 13.998-7.496 13.998-13.985 0-.21 0-.42-.015-.63A9.935 9.935 0 0024 4.59z"/></svg>`,
        whatsapp: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893A11.821 11.821 0 0020.465 3.488"/></svg>`,
        linkedin: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M20.447 20.452h-3.554v-5.569c0-1.328-.027-3.037-1.852-3.037-1.853 0-2.136 1.445-2.136 2.939v5.667H9.351V9h3.414v1.561h.046c.477-.9 1.637-1.85 3.37-1.85 3.601 0 4.267 2.37 4.267 5.455v6.286zM5.337 7.433c-1.144 0-2.063-.926-2.063-2.065 0-1.138.92-2.063 2.063-2.063 1.14 0 2.064.925 2.064 2.063 0 1.139-.925 2.065-2.064 2.065zm1.782 13.019H3.555V9h3.564v11.452zM22.225 0H1.771C.792 0 0 .774 0 1.729v20.542C0 23.227.792 24 1.771 24h20.451C23.2 24 24 23.227 24 22.271V1.729C24 .774 23.2 0 22.222 0h.003z"/></svg>`,
        behance: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M22.71 4.79H18.21V6.58H22.71V4.79zM10.44 10.67C11.32 10.1 11.83 9.23 11.83 8.14C11.83 6.25 10.44 4.79 7.85 4.79H1.29V19.21H8.14C10.93 19.21 13.14 17.69 13.14 15.1C13.14 13.5 12.34 12.14 10.44 10.67zM4.79 7.85H7.21C8.14 7.85 8.76 8.35 8.76 9.29C8.76 10.23 8.14 10.73 7.21 10.73H4.79V7.85zM7.85 16.15H4.79V13.07H7.85C8.97 13.07 9.69 13.68 9.69 14.61C9.69 15.54 8.97 16.15 7.85 16.15zM22.71 12C22.71 9.79 21.14 8.14 18.86 8.14C16.57 8.14 15 9.79 15 12C15 14.21 16.57 15.86 18.86 15.86C20.64 15.86 22.07 14.93 22.5 13.5H20.36C20.07 14.14 19.5 14.5 18.86 14.5C17.93 14.5 17.36 13.93 17.36 12.86H22.64C22.68 12.57 22.71 12.29 22.71 12zM17.36 11.14C17.36 10.07 17.93 9.5 18.86 9.5C19.79 9.5 20.36 10.07 20.36 11.14H17.36z"/></svg>`,
        dribbble: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M12 24C5.385 24 0 18.615 0 12S5.385 0 12 0s12 5.385 12 12-5.385 12-12 12zm10.12-10.358c-.35-.11-3.17-.953-6.384-.438 1.34 3.684 1.887 6.684 1.992 7.308 2.3-1.555 3.936-4.02 4.395-6.87zm-6.115 7.808c-.153-.9-.75-4.032-2.19-7.77l-.066.02c-5.79 2.015-7.86 6.025-8.04 6.4 1.73 1.358 3.92 2.166 6.29 2.166 1.42 0 2.77-.29 4-.816zm-11.62-2.58c.232-.4 3.045-5.055 8.332-6.765.135-.045.27-.084.405-.12-.26-.585-.54-1.167-.832-1.74C7.17 11.775 2.206 11.71 1.756 11.7l-.004.312c0 2.633.998 5.037 2.634 6.855zm-2.42-8.955c.46.008 4.683.026 9.477-1.248-1.698-3.018-3.53-5.558-3.8-5.928-2.868 1.35-5.01 3.99-5.676 7.17zM9.6 2.052c.282.38 2.145 2.914 3.822 6 3.645-1.365 5.19-3.44 5.373-3.702-1.81-1.61-4.19-2.586-6.795-2.586-.825 0-1.63.1-2.4.285zm10.335 3.483c-.218.29-1.935 2.493-5.724 4.04.24.49.47.985.68 1.486.08.18.15.36.22.53 3.41-.43 6.8.26 7.14.33-.02-2.42-.88-4.64-2.31-6.38z"/></svg>`,
        tiktok: `<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="#333"><path d="M12.525.02c1.31-.02 2.61-.01 3.91-.02.08 1.53.63 3.09 1.75 4.17 1.12 1.11 2.7 1.62 4.24 1.79v4.03c-1.44-.05-2.89-.35-4.2-.97-.57-.26-1.1-.59-1.62-.93-.01 2.92.01 5.84-.02 8.75-.08 1.4-.54 2.79-1.35 3.94-1.31 1.92-3.58 3.17-5.91 3.21-1.43.08-2.86-.31-4.08-1.03-2.02-1.19-3.44-3.37-3.65-5.71-.02-.5-.03-1-.01-1.49.18-1.9 1.12-3.72 2.58-4.96 1.66-1.44 3.98-2.13 6.15-1.72.02 1.48-.04 2.96-.04 4.44-.99-.32-2.15-.23-3.02.37-.63.41-1.11 1.04-1.36 1.75-.21.51-.15 1.07-.14 1.61.24 1.64 1.82 3.02 3.5 2.87 1.12-.01 2.19-.66 2.77-1.61.19-.33.4-.67.41-1.06.1-1.79.06-3.57.07-5.36.01-4.03-.01-8.05.02-12.07z"/></svg>`
      };
      base64Icons[platform] = `data:image/svg+xml;base64,${btoa(iconSvgs[platform])}`;
    }
  }
  
  return base64Icons;
}

/**
 * Generate HTML signature from data (Email-compatible with inline styles, matching the new design)
 */
async function generateSignatureHtml(data) {
  // Generate QR code for the user's profile or website, with appstore as fallback
  let qrUrl = "";
  if (data.website && data.website !== "N/A") {
    qrUrl = `https://${data.website}`;
  } else if (data.apiData && data.apiData.appstore && data.apiData.appstore[0]) {
    qrUrl = data.apiData.appstore[0];
  } else if (data.email && data.email !== "N/A") {
    qrUrl = `mailto:${data.email}`;
  } else {
    // Default fallback to a generic LinkedIn profile page
    qrUrl = "https://www.linkedin.com/";
  }
  
  // Always generate a QR code - no fallback to static image
  const qrCodeDataURL = await generateQRCode(qrUrl, 75);
  
  console.log("QR URL for signature:", qrUrl);
  console.log("Generated QR code:", qrCodeDataURL ? "Success" : "Failed");
  
  // Get base64 encoded social media icons
  const iconBase64 = await getSocialIconsBase64();
  
  // Get base64 encoded contact icons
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
  
  // Hide success message after 3 seconds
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
