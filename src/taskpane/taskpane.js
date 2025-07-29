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
 * Fetch signature data from API
 */
async function loadSignatureData() {
  try {
    showLoadingSpinner(true);
    hideError();
    hideSignatureCard();
    
    // TODO: Replace this with your actual API endpoint
    // For now, we'll use mock data
    const mockData = await getMockSignatureData();
    
    // If you have a real API, use this instead:
    // const response = await fetch('YOUR_API_ENDPOINT');
    // const data = await response.json();
    
    signatureData = mockData;
    populateSignatureCard(signatureData);
    showSignatureCard();
    
  } catch (error) {
    console.error('Error loading signature data:', error);
    showError('Failed to load signature data. Please try again.');
  } finally {
    showLoadingSpinner(false);
  }
}

/**
 * Mock signature data (replace with actual API call)
 */
async function getMockSignatureData() {
  // Simulate API delay
  await new Promise(resolve => setTimeout(resolve, 1000));
  
  return {
    name: "Ahmed Ben Salem",
    title: "Senior Software Engineer",
    company: "Rabt Technologies",
    email: "ahmed.bensalem@rabt.tech",
    phone: "+216 20 123 456",
    website: "www.rabt.tech",
    avatar: "https://images.unsplash.com/photo-1472099645785-5658abf4ff4e?w=80&h=80&fit=crop&crop=face&auto=format&q=80",
    socialLinks: {
      linkedin: "https://linkedin.com/in/ahmedbensalem",
      twitter: "https://twitter.com/ahmedbensalem"
    }
  };
}

/**
 * Populate the signature card with data
 */
function populateSignatureCard(data) {
  document.getElementById("user-name").textContent = data.name;
  document.getElementById("user-title").textContent = data.title;
  document.getElementById("user-company").textContent = data.company;
  document.getElementById("user-email").innerHTML = `<i class="fas fa-envelope text-primary me-2"></i>${data.email}`;
  document.getElementById("user-phone").innerHTML = `<i class="fas fa-phone text-primary me-2"></i>${data.phone}`;
  document.getElementById("user-website").innerHTML = `<i class="fas fa-globe text-primary me-2"></i>${data.website}`;
  document.getElementById("user-avatar").src = data.avatar;
  
  // Update social links
  if (data.socialLinks.linkedin) {
    document.getElementById("linkedin-link").href = data.socialLinks.linkedin;
  }
  if (data.socialLinks.twitter) {
    document.getElementById("twitter-link").href = data.socialLinks.twitter;
  }
}

/**
 * Insert signature into email body
 */
async function insertSignature() {
  if (!signatureData) {
    showError('No signature data available');
    return;
  }
  
  try {
    const signatureHtml = generateSignatureHtml(signatureData);
    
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
  if (!signatureData) {
    showError('No signature data available for preview');
    return;
  }
  
  const previewHtml = generateSignatureHtml(signatureData);
  document.getElementById("signature-preview-content").innerHTML = previewHtml;
  document.getElementById("signature-preview").classList.remove("d-none");
}

/**
 * Hide signature preview
 */
function hideSignaturePreview() {
  document.getElementById("signature-preview").classList.add("d-none");
}
