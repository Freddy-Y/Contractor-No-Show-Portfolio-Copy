# Contractor-No-Show-Portfolio-Version (Project #1)
### Summary

Automates the collection of worker requests and worksite reassignments. Uses Python Colab to work with Excel data extracted using VBA. 

### Description 

NOTE: This is a mock-up of a real project I created during the second week of an internship. All of the code logic remains the same, but all associated data has been stripped and replaced with synthetic data so as to comply with confidentiality agreements. My employer will be anonymously referred to as "Company A". 

When contractors come to Company A and request construction flaggers (cfs), they sometimes end up not showing up at the worksite as previously agreed. When this happens, Company A has two options: bring the construction flaggers back to their headquarters, or reassign the construction flaggers to a different worksite. This information is recorded on an internal spreadsheet titled "CF Tracking Summary Week # 28 2025" via Excel notes (also known as unthreaded comments). 

This project uses Microsoft Excel's Visual Basic for Applications to extract those comments and other crucial data and export them to a separate spreadsheet. It then uses Python's Data Analysis library, Pandas, to convert the spreadsheet into a dataframe via CSV and to automate the collection of the following information: Flagging Quarters, and the Number of Reassigned Flaggers. That information is recorded onto the spreadsheet titled "Contractor No Show - Count by Date  - YTD 2025", which is exported once again.