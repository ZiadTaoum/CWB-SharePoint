// LostandFound.tsx
import * as React from 'react';
import styles from './LostandFound.module.scss';
import { ILostandFoundProps } from './ILostandFoundProps';
import { spfi, SPFI } from '@pnp/sp';
import { SPFx } from '@pnp/sp/presets/all';
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

import { awardStarPoints } from '../services/StarPointsService';

import { useEffect, useState, useRef } from 'react';

interface IListItem {
  EnglishItemName: string;
  EnglishDescription: string;
  DateReported: string;
  Location: string;
  EnglishStatus: string;
  EnglishContactInfo: string;
  Id?: number;
}

const LostandFound: React.FC<ILostandFoundProps> = (props) => {
  const [items, setItems] = useState<IListItem[]>([]);
  const [sp] = useState<SPFI>(() => spfi().using(SPFx(props.context)));
  const [formType, setFormType] = useState<'Found' | 'Lost'>('Found');
  const [englishItemName, setEnglishItemName] = useState<string>('');
  const [dateReported, setDateReported] = useState<string>('');
  const [location, setLocation] = useState<string>('');
  const [englishDescription, setEnglishDescription] = useState<string>('');
  const [imageFile, setImageFile] = useState<File | null>(null);
  const [isSubmitting, setIsSubmitting] = useState<boolean>(false);
  const [successMessage, setSuccessMessage] = useState<string>('');

  const fileInputRef = useRef<HTMLInputElement>(null);

  // Function to convert file to base64


  const fetchItems = async () => {
    try {
      const data = await sp.web.lists.getByTitle("LostandFound").items
        .select("Id", "EnglishItemName", "EnglishDescription", "DateReported", "Location", "EnglishStatus", "EnglishContactInfo")
        .top(10)();
      setItems(data);
    } catch (error) {
      console.error("Error fetching items:", error);
    }
  };

  useEffect(() => {
    fetchItems();
  }, []);

  const handleDateChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedDate = e.target.value;
    setDateReported(selectedDate);
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      setImageFile(e.target.files[0]);
    }
  };

const handleSubmit = async () => {
  // if (!englishItemName) {
  //   setSuccessMessage("Please enter at least the item name.");
  //   setTimeout(() => setSuccessMessage(''), 3000);
  //   return;
  // }

  try {
    setIsSubmitting(true);
    console.log("[SUBMIT] Starting form submission...");

    const dateObj = dateReported ? new Date(dateReported) : new Date();
    const formattedDate = dateObj.toISOString();
    console.log("[SUBMIT] Date processed:", formattedDate);

    const newItem = {
      EnglishItemName: englishItemName,
      EnglishDescription: englishDescription,
      DateReported: formattedDate,
      Location: location,
      EnglishStatus: formType,
    };

    console.log("[SUBMIT] Creating list item with data:", newItem);
    
    // METHOD 1: Try standard add with select
    let itemId: number | undefined;
    try {
      const result = await sp.web.lists.getByTitle("LostandFound").items
        .select("Id")
        .add(newItem);
      itemId = result.data?.Id;
      console.log("[METHOD 1] Item created with ID:", itemId);
    } catch (method1Error) {
      console.warn("[METHOD 1] Standard add failed, trying alternative:", method1Error);
    }

    // METHOD 2: If ID not found, try getting the most recently created item
    if (!itemId) {
      try {
        const recentItems = await sp.web.lists.getByTitle("LostandFound").items
          .select("Id")
          .orderBy("Created", false)
          .top(1)();
        itemId = recentItems[0]?.Id;
        console.log("[METHOD 2] Got ID from recent items:", itemId);
      } catch (method2Error) {
        console.warn("[METHOD 2] Recent items query failed:", method2Error);
      }
    }

    // METHOD 3: If still no ID, try filtering by unique fields
    if (!itemId) {
      try {
        const filteredItems = await sp.web.lists.getByTitle("LostandFound").items
          .select("Id")
          .filter(`EnglishItemName eq '${englishItemName}' and Location eq '${location}'`)
          .orderBy("Created", false)
          .top(1)();
        itemId = filteredItems[0]?.Id;
        console.log("[METHOD 3] Got ID from filtered query:", itemId);
      } catch (method3Error) {
        console.warn("[METHOD 3] Filtered query failed:", method3Error);
      }
    }

    if (!itemId) {
      throw new Error("Could not determine the ID of the created item");
    }

    // ATTACH FILE IF EXISTS
    if (imageFile) {
      console.log("[ATTACHMENT] Preparing to attach file:", {
        name: imageFile.name,
        size: imageFile.size,
        type: imageFile.type
      });

      try {
        await sp.web.lists
          .getByTitle("LostandFound")
          .items.getById(itemId)
          .attachmentFiles.add(imageFile.name, imageFile);
        console.log("[ATTACHMENT] File attached successfully");
      } catch (attachmentError) {
        console.error("[ATTACHMENT ERROR] Failed to attach file:", {
          error: attachmentError,
          details: JSON.stringify(attachmentError, Object.getOwnPropertyNames(attachmentError))
        });
        // Continue with submission even if attachment fails
      }
    }

    // AWARD POINTS
    const userEmail = props.context.pageContext.user.email;
    console.log("[REWARD] Awarding points to user:", userEmail);
    await awardStarPoints(sp, userEmail, 10);
    console.log("[REWARD] Points awarded successfully");

    // RESET FORM
    setEnglishItemName('');
    setDateReported('');
    setLocation('');
    setEnglishDescription('');
    setImageFile(null);
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }

    setSuccessMessage("Thank you! Your item has been submitted.");
    setTimeout(() => setSuccessMessage(''), 3000);

    // REFRESH LIST
    console.log("[SUBMIT] Refreshing items list...");
    await fetchItems();
    console.log("[SUBMIT] Process completed successfully");
  } catch (error) {
    console.error("[SUBMIT ERROR] Form submission failed:", {
      error: error,
      details: JSON.stringify(error, Object.getOwnPropertyNames(error))
    });
    setSuccessMessage("Submission failed. Please try again.");
  } finally {
    setIsSubmitting(false);
  }
};





  return (
    <section className={styles.container}>
      <div className={styles.header}>
        <h2>Report what's lost, return what's found</h2>
        <a href="#" className={styles.viewAll}>View All</a>
      </div>
      
      <div className={styles.pointsInfo}>
        Found or lost something? Report it and earn <span className={styles.points}>10 points</span> as a thank you!
      </div>
      
      <div className={styles.formContainer}>
        <h3>Submit Form</h3>
        
        <div className={styles.radioGroup}>
          <label className={styles.radioLabel}>
            <input 
              type="radio" 
              name="formType" 
              checked={formType === 'Found'} 
              onChange={() => setFormType('Found')}
            />
            <span>Found</span>
          </label>
          
          <label className={styles.radioLabel}>
            <input 
              type="radio" 
              name="formType" 
              checked={formType === 'Lost'} 
              onChange={() => setFormType('Lost')}
            />
            <span>Lost</span>
          </label>
        </div>
        
        <div className={styles.inputGroup}>
          <div className={styles.inputWrapper}>
            <input 
              type="text" 
              placeholder="Item Name" 
              value={englishItemName}
              onChange={(e) => setEnglishItemName(e.target.value)}
              className={styles.textInput}
              // required
            />
          </div>
          
          <div className={styles.dateWrapper}>
            <input 
              type="date" 
              value={dateReported}
              onChange={handleDateChange}
              className={styles.date}
            />
            <div className={styles.dateIcon}>

            </div>
          </div>
          
          <div className={styles.locationWrapper}>
            <input 
              type="text" 
              placeholder="Location" 
              value={location}
              onChange={(e) => setLocation(e.target.value)}
              className={styles.location}
              // required
            />
            <div className={styles.locationIcon}>
              <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                <path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0118 0z" />
                <circle cx="12" cy="10" r="3" />
              </svg>
            </div>
          </div>
          
          <textarea 
            placeholder="Description" 
            value={englishDescription}
            onChange={(e) => setEnglishDescription(e.target.value)}
            className={styles.description}
          />
          
          <div className={styles.fileUploadWrapper}>
            <input 
              type="file"
              ref={fileInputRef}
              onChange={handleFileChange}
              className={styles.fileInput}
              id="photo-upload"
              accept="image/*"
            />
            <label htmlFor="photo-upload" className={styles.fileInputLabel}>
              <div className={styles.fileIcon}>
                <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
                  <rect x="3" y="3" width="18" height="18" rx="2" ry="2" />
                  <circle cx="8.5" cy="8.5" r="1.5" />
                  <polyline points="21 15 16 10 5 21" />
                </svg>
              </div>
              <span>{imageFile ? imageFile.name : 'Choose a photo'}</span>
            </label>
          </div>
          
          <button 
            onClick={handleSubmit} 
            className={styles.submitButton}
            disabled={isSubmitting}
          >
            {isSubmitting ? 'Submitting...' : 'Submit'}
          </button>
        </div>
        {successMessage && (
  <div className={styles.successMessage}>
    {successMessage}
  </div>
)}

      </div>
      
      <div className={styles.grid}>
        {items.map((item, index) => (
          <div key={index} className={styles.card}>
          </div>
        ))}
      </div>
    </section>
  );
};

export default LostandFound;