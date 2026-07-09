### Eagle-to-PPT Automation

This project streamlines the generation of project case study reports by integrating Python-pptx with the Eagle Digital Asset Management (DAM) system. It enables the automated conversion of selected images from Eagle into standardized, professional PowerPoint presentations.





#### Key Features

* One-Click Generation: Instantly extracts image paths from Eagle to generate reports in seconds, eliminating manual searching and dragging.
* Intelligent Layout: Built-in algorithms automatically calculate the optimal layout based on image count and orientation (landscape/portrait).
* Metadata-Driven Footer: Automatically identifies the project/activity folder and populates the PPT footer with accurate information, ensuring clear archival logic.
* Image Orientation Correction: Uses the PIL library to automatically detect and fix EXIF orientation, ensuring images are displayed correctly.
* Template Integrity: Utilizes XML-level node injection to support company templates, ensuring inserted images strictly adhere to predefined placeholders.





### Project Structure

* eagle\_to\_pptx.py: The core script handling path parsing, layout calculation, and PPT generation.
* activity\_mapping.json: A mapping configuration file for handling special activity names or missing metadata.
* temple1.pptx: The standardized presentation template featuring predefined metadata placeholders.





### Tech Stack

* Python 3.xpython-pptx: For PPT structure manipulation.
* lxml: For XML-level template compatibility and placeholder injection.
* Pillow (PIL): For EXIF data parsing and image processing.





### Quick StartInstall

* Configuration: Update activity\_mapping.json if custom activity naming is required.
* Execution: Select target images in Eagle and run the script to generate your professional case study report.

