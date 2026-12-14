export interface IOffer {
    id: number;
    title: string;
    englishTitle: string;
    description: string;
    arabicDescription: string;
    eligibility: string;
    arabicEligibility: string;
    imageUrl: string;
    link: string;
    startDate: Date;
    endDate: Date;
    category: string;
    isFeatured: boolean;
  }
  