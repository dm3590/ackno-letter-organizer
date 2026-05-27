# ackno-letter-organizer

In the Advancement department at Manhattan University, acknowledgement letters are a key part of the stewardship process, and the grand majority of gifts (all under $5,000) are acknowledged using pre-created fund-specific templates in the program ReceipterPro. ReceipterPro generates a single PDF containing all of the acknowledgements from a session, with one letter per page, and the letters are generated in the order in which they are received. This, however, poses efficiency issues, as letters are printed on different letterhead and signed by different gift officers depending on the size of the gift. 

Recognizing this issue, I wrote a simple PDF organizer in Python (using Flask for continuous reuse; I was also familiar with Flask prior to scripting this program). The program reads a PDF, searches for a dollar amount and and author, and organizers the letters in ascending order. It then returns a new, sorted PDF and outputs the page ranges for each author in the terminal. 

This program has more than halved the amount of time spent on acknowledgement letters, freeing up time for other critical fundraising and support activities. I presented it to my direct supervisor after completing it and showed that it worked, and we have since deployed it in the acknowledgement workflow on a daily basis.

While this is somewhat different than a traditional data analysis/cleaning/processing program, it nonetheless demonstrates my problem-solving approach, as well as my ability to not only identify inefficiencies in workflows, but to address them using innovative novel approaches. It also shows my ability to communicate effectively about data and technology to non-technical stakeholders in a workplace environment.
