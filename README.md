# ERP Item Cost Type Automation Tool

This project is a web-based tool designed to automate the process of changing the cost type for items within an ERP system. It provides a user-friendly interface for bulk-updating item records by generating the necessary SQL scripts, while intelligently excluding items that are not eligible for updates (e.g., items with on-hand inventory or in-flight jobs).

This tool was developed to solve a real-world business problem, replacing a manual, error-prone, and time-consuming process with an efficient, reliable, and automated solution.

## Features

- **Web-Based Interface**: Simple and intuitive UI for easy access and use.
- **Dual Input Methods**:
  - **Text Input**: Process a list of comma-separated item IDs.
  - **File Upload**: Process a large number of items from an Excel (`.xlsx`) file.
- **Intelligent Exclusion Logic**: Automatically queries the database to check for conditions that would prevent a cost type change (e.g., on-hand inventory, allocated quantity, work-in-progress).
- **Dynamic SQL Generation**: Generates `INSERT` and `UPDATE` statements for two separate database environments (e.g., a legacy and a modern ERP system) based on the filtered list of eligible items.
- **Report Generation**: Produces an Excel report detailing all the items that were excluded and the reasons for their exclusion.
- **Zipped Output**: Bundles the generated SQL scripts and the exclusion report into a single `.zip` file for convenient download.

## Tech Stack

- **Backend**:
  - **Node.js**: JavaScript runtime environment.
  - **Express.js**: Web framework for creating the API and serving the frontend.
  - **ODBC**: For connecting to and querying Oracle databases.
  - **Multer**: Middleware for handling file uploads.
  - **Archiver**: For creating the downloadable `.zip` archive.
  - **xlsx**: For parsing uploaded Excel files and generating the Excel report.

- **Frontend**:
  - **HTML5**: For the structure of the web page.
  - **CSS3**: For styling the user interface.
  - **JavaScript (ES6+)**: For client-side logic, API requests (`fetch`), and handling user interactions.

## Project Structure

```
project-root/
├── server.js           # The main Express.js server and API endpoints.
├── mainServer.js       # The core business logic for querying databases and generating SQL.
├── index.html          # The frontend UI for the application.
├── package.json        # Project dependencies and scripts.
└── README.md           # This file.
```

## Setup and Installation

### Prerequisites

- **Node.js**: Make sure you have Node.js installed (v14 or higher recommended).
- **ODBC Drivers**: You must have the appropriate Oracle ODBC drivers installed and configured on the machine running the server, with DSNs that match those in the connection strings.

### Installation

1.  **Clone the repository:**
    ```bash
    git clone <your-repository-url>
    cd <repository-folder>
    ```

2.  **Install dependencies:**
    ```bash
    npm install
    ```

3.  **Configure the backend:**
    Open `mainServer.js` and update the placeholder values in the database connection strings and SQL queries to match your environment.

    **Example:**
    ```javascript
    // In mainServer.js

    // Replace 'YOUR_DSN_91', 'YOUR_DB_91', etc. with your actual configuration.
    const connection = await odbc.connect(`DSN=YOUR_DSN_91;DBQ=YOUR_DB_91;...`);

    // Replace 'YOUR_SCHEMA', 'YOUR_BUSINESS_UNIT', etc. in the SQL queries.
    const costMethodQuery = `SELECT ... FROM YOUR_SCHEMA.PS_CM_ITEM_METHOD WHERE BUSINESS_UNIT = 'YOUR_BUSINESS_UNIT' ...`;
    ```

## How to Run

1.  **Start the server:**
    ```bash
    node server.js
    ```
    The server will start and listen on `http://localhost:3000`.

2.  **Access the application:**
    Open the `index.html` file in your web browser.

## How to Use

1.  **Option 1: Text Input**
    - Paste a list of comma-separated item IDs into the text area.
    - Click the "Process Text" button.

2.  **Option 2: File Upload**
    - Prepare an Excel file where column `A` contains the list of item IDs (with a header in cell `A1`).
    - Click "Choose File" and select your Excel file.
    - Click the "Process File" button.

After processing, the browser will automatically download a `CostTypeChangeFiles.zip` file containing the generated SQL scripts and an Excel report of any excluded items.

## A Note on Anonymization

This project has been anonymized for public demonstration. All sensitive information, including database connection strings, credentials, and specific business unit identifiers, has been replaced with placeholders (e.g., `YOUR_SCHEMA`, `YOUR_BUSINESS_UNIT`).

The table names have been left in place as they reflect standard naming conventions for a common ERP system and are essential for understanding the complex SQL logic, which is the core of this project's functionality.
