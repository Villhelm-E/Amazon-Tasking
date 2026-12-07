# Amazon-Tasking
This project is my attempt to solve a need my employer, Ontario Refrigeration, suddenly had when we took on Amazon as a client to do their HVAC. Our ERP was not capable of creating interactive PDFs, and Amazon required our technicians to fill out these PDFs with checkboxes and text fields. We could have office employees manually add checkboxes and fields to these PDFs, but it was not scalable when we were dealing with 150 sites (the first year); with 5 to 200 units each; 9 to 31 checkboxes per unit; generated 4 times a year. Upper management came to us, the IT department, asking if we could figure out a way to satisfy the following requirements:

## Requirements
1. The final document must look presentable for Amazon.
2. The workflow must be usable from beginning to end without IT needing to be involved.
3. Assume the end user has low technical ability.
4. Tasks and equipment lists must be fillable by technicians in the field.
5. The sytem must handle split surveys and split *Preventative Maintenances (PMs)*.
6. Each unit's *Tasking (checklist technician fills out)* must be on its own page.
7. The system must generate spring, fall, annual, and belt *PMs*

Ideally, this would be a web app but we don't have any software developers. I do know some VBA and Javascript and I saw a potential workflow so I took on the project solo, starting with a feasibility study. I learned I have the skills to deliver a viable solution.

## The Old Workflow
### Creating the Equipment List
1. Technicians filled out equipment lists in a PDF template on their iPads.
2. The technician would email the finished equipment list to the office, which would reference as the most current.
### Generating the *Tasking*
3. The office would enter the equipment list into our ERP.
4. Once entered in the ERP, it would generate a non-fillable PDF and email the *Tasking* to a tech.
5. The tech would perform all the tasks but because it wasn't interactable, there was no paper trail.

## My New Workflow
### Creating the Equipment List
1. The office sends the technician/technicians an Equipment List Template. This is a spreadsheet that allows technicians to easily copy/paste, auto-increment, and sort units. I also added conditional formatting to signal the technician to double-check their work.
2. The tech sends the equipment list to the office. The office copies the contents into their Master Equipment List. This spreadsheet contains all sites pertaining to that office.
### Generating the Tasking
3. The user presses the ribbon button in the Master Equipment List that exports the equipment list to a JSON file. The office needs to press this button whenever they make changes/updates to their Master Equipment List.
4. The user opens the Tasking Generator. This is a PDF that imports the JSON file exported from the previous step. The user chooses the site and PM type from a drop-down, enters the SO, and then hits the Generate Tasking button. This button generates a page for each unit in the equipment list with the appropriate *Tasking* for the unit type and PM type.
5. The user saves the PDF and sends to the technician to fill out.
6. The technician fills out the form and sends it back to the office.
7. If multiple technicians filled out the *Tasking* for a single site, there is a process the office needs to follow to consolidate the *Tasking* documents.
8. Once the *Tasking* document is cleaned up, they can upload to Amazon's portal.

## The Implementation
I worked with technicians and the Operations Manager to understand the *PM* scopes Amazon provided and created the *Tasking* templates. I got it to a point that it could generate *Tasking* documents, but the process was not user-friednly yet. During this transition period, I was converting their equipment lists to spreadsheets and generating their *PMs*. I shadowed a technician while doing a survey on an iPad to inform the design of the Equipment List Template. In theory the spreadsheet could also be filled out by multiple techs simultaneously through OneDrive, but we ran into sync issues with poor cell service and abandoned that feature.

Once the first user-friendly version was ready, I hosted video training sessions with the Service Supervisor; Operations Manager; all Service Managers and Dispatchers; and at least one technician from each office to teach them the workflow. I took feedback to address edge cases and created a manual for everyone to reference. Amazon liked the design of my *Tasking* so much they want to make it a required format for all Amazon sites.

## Planned Features
Automated cleanup of the equipment list such as adding lead zeros and alphabetizing units

## End of Life
The company is planning on moving to a modern ERP in the near future, which will make this whole workflow obsolete. Thus I won't be making many more updates.