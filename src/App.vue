<template>
  <div class="container">
    <h2>Employee Image Processor</h2>

    <div class="section">
      <h3>1. Upload Masterlist Excel</h3>
      <input type="file" @change="handleMasterlistUpload" accept=".xlsx, .xls" />
      <p v-if="masterList.length" class="success">
        Loaded {{ masterList.length }} employees.
      </p>
    </div>

    <div class="section">
      <h3>2. Upload Pictures Folder</h3>
      <input 
        type="file" 
        @change="handleImagesUpload" 
        multiple 
        webkitdirectory 
        accept="image/*"
      />
      <p v-if="imageFiles.length">
        Selected {{ imageFiles.length }} images.
      </p>
    </div>

    <div class="section">
      <button 
        @click="processFiles" 
        :disabled="processing || !masterList.length || !imageFiles.length"
        class="primary-btn"
      >
        {{ processing ? `Processing... (${progress}%)` : 'Process & Download Zip' }}
      </button>
      
      <div v-if="logs.length" class="logs">
        <div v-for="(log, index) in logs" :key="index" :class="log.type">
          {{ log.message }}
        </div>
      </div>
    </div>
  </div>
</template>

<script setup>
import { ref } from 'vue';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { saveAs } from 'file-saver';

// --- State ---
const masterList = ref([]);
const imageFiles = ref([]);
const processing = ref(false);
const progress = ref(0);
const logs = ref([]);

const normalizeString = (input) => {
  if (!input) return "";
  return input.normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/Ñ/g, "N")
    .replace(/ñ/g, "n");
};

// 1. Handle Excel Upload
const handleMasterlistUpload = async (event) => {
  const file = event.target.files[0];
  if (!file) return;

  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  masterList.value = XLSX.utils.sheet_to_json(sheet);
  addLog(`Masterlist loaded with ${masterList.value.length} records.`, 'info');
};

// 2. Handle Images Upload
const handleImagesUpload = (event) => {
  // Convert FileList to Array and filter for images
  imageFiles.value = Array.from(event.target.files).filter(f => 
    f.name.toLowerCase().endsWith('.jpg') || f.name.toLowerCase().endsWith('.jpeg')
  );
  addLog(`${imageFiles.value.length} valid JPG images found.`, 'info');
};

// 3. Compress Image
const compressImage = (file) => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.readAsDataURL(file);
    
    reader.onload = (event) => {
      const img = new Image();
      img.src = event.target.result;
      
      img.onload = () => {
        const canvas = document.createElement('canvas');
        const ctx = canvas.getContext('2d');

        // Logic: Resize to width 1024, maintain aspect ratio
        const scaleFactor = 1024 / img.width;
        canvas.width = 1024;
        canvas.height = img.height * scaleFactor;

        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

        // Compress to JPEG with 0.8 quality
        canvas.toBlob((blob) => {
          if (blob) {
            resolve(blob);
          } else {
            reject(new Error('Canvas conversion failed'));
          }
        }, 'image/jpeg', 0.8);
      };
      
      img.onerror = (err) => reject(err);
    };
  });
};

// 4. Main Process
const processFiles = async () => {
  processing.value = true;
  logs.value = []; // Clear old logs
  const zip = new JSZip();
  const formattedFolder = zip.folder("formatted-pictures");
  const unformattedFolder = zip.folder("unformatted-pictures");
  let newExcelData = [];
  
  let processedCount = 0;

  for (const file of imageFiles.value) {
    try {
      const parts = file.name.split(' - ');
      const name = parts[0].trim();
      const normalizedName = normalizeString(name.toUpperCase());

      // Find employee
      const employee = masterList.value.find(emp => {
        return normalizeString(emp['FULL NAME']) === normalizedName;
      });

      if (employee) {
        // --- Match Found Logic ---
        let hrid = String(employee.HRID).replace(/^CGC-0*/, '');
        
        // Name formatting logic
        const fullName = normalizeString(employee['FULL NAME']);
        const nameParts = fullName.split(', ');
        const lastName = nameParts[0].trim();
        const firstMiddle = nameParts[1]?.trim() || '';
        const firstNameParts = firstMiddle.split(' ');
        const middleInitial = firstNameParts.length > 1 ? firstNameParts.pop()?.charAt(0).toUpperCase() : '';
        const firstName = firstNameParts.join(' ');

        const formattedName = `${firstName} ${lastName}`.toUpperCase().trim();
        const formattedFilename = `${hrid}_${formattedName}.jpg`;

        // Compress Image
        const compressedBlob = await compressImage(file);
        
        // Check size limit (200KB = 204800 bytes)
        // Note: If > 200KB, we still save it, but log a warning
        if (compressedBlob.size > 200 * 1024) {
          addLog(`Warning: ${formattedFilename} is ${Math.round(compressedBlob.size/1024)}KB`, 'warning');
        }

        // Add to Zip
        formattedFolder.file(formattedFilename, compressedBlob);

        // Add to Excel Data
        newExcelData.push({ 
          "*Person ID": hrid, 
          '*Organization': '', 
          "*Person Name": formattedName, 
          "*Gender": '', 
        });

        addLog(`Processed: ${formattedFilename}`, 'success');

      } else {
        // --- No Match Logic ---
        // Add original file to unformatted folder
        unformattedFolder.file(file.name, file);
        addLog(`No match: ${file.name}`, 'error');
      }

    } catch (err) {
      console.error(err);
      addLog(`Error processing ${file.name}`, 'error');
    }

    // Update Progress
    processedCount++;
    progress.value = Math.round((processedCount / imageFiles.value.length) * 100);
    
    // Allow UI to update (prevent freeze)
    await new Promise(r => setTimeout(r, 0));
  }

  // Generate Excel
  const newSheet = XLSX.utils.json_to_sheet(newExcelData);
  const newWorkbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(newWorkbook, newSheet, 'Person Data');
  const excelBuffer = XLSX.write(newWorkbook, { bookType: 'xlsx', type: 'array' });
  
  // Add Excel to Zip
  zip.file("Person_Data_Template.xlsx", excelBuffer);

  // Generate and Download Zip
  addLog('Generating ZIP file...', 'info');
  const content = await zip.generateAsync({ type: "blob" });
  saveAs(content, "processed_employee_data.zip");

  processing.value = false;
  addLog('Done! Download started.', 'success');
};

const addLog = (msg, type) => {
  logs.value.unshift({ message: msg, type }); // Add to top
};
</script>

<style scoped>
    .container { 
        max-width: 600px; 
        margin: 0 auto; 
        padding: 20px; 
        font-family: sans-serif; 
    }
    .section { 
        margin-bottom: 20px; 
        border: 1px solid #ddd; 
        padding: 15px; 
        border-radius: 8px; 
    }
    .primary-btn { 
    background-color: #42b983; 
    color: white; 
    border: none; 
    padding: 10px 20px; 
    border-radius: 4px; 
    cursor: pointer; 
    font-size: 16px;
    }
    .primary-btn:disabled { 
        background-color: #ccc; 
        cursor: not-allowed; 
    }
    .logs { 
    margin-top: 15px; 
    max-height: 200px; 
    overflow-y: auto; 
    background: #f4f4f4; 
    padding: 10px; 
    border-radius: 4px; 
    font-size: 12px;
    }
    .success { 
        color: green; 
    }
    .error { 
        color: red; 
    }
    .warning { 
        color: orange; 
    }
    .info { 
        color: blue; 
        }
</style>