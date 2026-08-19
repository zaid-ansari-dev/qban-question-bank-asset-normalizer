const fs = require('fs');
const path = require('path');
const readline = require('readline');
const XLSX = require('xlsx');
const AdmZip = require('adm-zip');

function askQuestion(query){
    const rl = readline.createInterface({
        input: process.stdin,
        output: process.stdout
    });

    return new Promise(resolve => {
        rl.question(query, (answer) => {
            rl.close();
            resolve(answer.trim());
        });
    });
}

function cleanPath(input){
    if(!input || typeof input !== 'string') return '';

    let cleaned = input.replace(/^&\s*['"]?/, '').replace(/['"]?$/, '');
    cleaned = cleaned.replace(/^['"]|['"]$/g, '');

    cleaned = cleaned.trim();
    return cleaned;
}

function isDirectory(inputPath){
    try{
        const stats = fs.statSync(inputPath);
        return stats.isDirectory();
    }catch(error){
        return false;
    }
}

function parseArgs(){
    const args = process.argv.slice(2)
    const parsed = {};
    
    for (let i = 0; i < args.length; i++){
        
        if(args[i] === '--excel') parsed.excelPath = cleanPath(args[++i]);
        else if (args[i] === '--zip') parsed.zipPath = cleanPath(args[++i]);
        else if (args[i] === '--output') parsed.outputDir = cleanPath(args[++i]);
        else if (args[i] === '--dry-run') parsed.dryRun = true;
    }

    return parsed;
}

function extractZip(zipPath, targetDir){
    
    if(!fs.existsSync(zipPath)){
        throw new Error(`ZIP file not found: ${zipPath}`);
    }

    console.log(`📦 Extracting ZIP: ${zipPath}`);
    
    const zip = new AdmZip(zipPath);
    
    if(!fs.existsSync(targetDir)){
        fs.mkdirSync(targetDir, { recursive: true });
    }

    zip.extractAllTo(targetDir, true);

    console.log(`✅ Extraction complete. Files extract to: ${targetDir}`);

    return targetDir;

}

function readExcel(filePath){
    if(!fs.existsSync(filePath)){
        throw new Error(`Excel file not found: ${filePath}`);
    }
        const workbook = XLSX.readFile(filePath);
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        const data = XLSX.utils.sheet_to_json(sheet);
        
        console.log(`✅ Loaded ${data.length} rows from Excel.`);

        return data;
    
}

function extractHashFromFilename(filename){
    
    if(!filename || typeof filename !== 'string') return null;
    const match = filename.match(/^(?:QUES_ENG|SOLU_ENG)_(.+)\.png$/);
    return match ? match[1] : null;
}

function processAssets(data, extractPath, dryRun){

    console.log(`🔄 Processing ${data.length} rows...`);
    const report = [];
    let renamedCount = 0;

    data.forEach((row,index) => {
        
        const questionNumber = row['Display Order*'];
        const qbgId = row['QBG Question id'];
        const qImage = row['Question Image'];
        const sImage = row['Sol Image'];

        if(!questionNumber){
            report.push({
                qNum: index + 1,
                status: 'SKIPPED',
                warnings: ['Missing Display Order']
            });

            return;
        }

        const entry = {
            qNum: questionNumber,
            qFound: 'N/A',
            sFound: 'N/A',
            status: 'OK',
            warnings: []
        };

        
        if(qImage && qImage.trim() !== ''){
            
            const oldPath = path.join(extractPath, qImage);
            const newPath = path.join(extractPath, `Q${questionNumber}.png`);
            const hashFromFile = extractHashFromFilename(qImage);

            if(hashFromFile && qbgId &&  hashFromFile !== qbgId){
                entry.warnings.push(
                    `⚠️ Hash mismatch! Filename hash (${hashFromFile}) does not match QBG ID (${qbgId})`
                );
                entry.status = 'WARNING';
            }

            if (fs.existsSync(oldPath)){
                
                if(fs.existsSync(newPath) && !dryRun){
                    entry.warnings.push(`⚠️ Target already exists: Q${questionNumber}.png (overwriting)`);
                }

                if(!dryRun){
                    fs.renameSync(oldPath, newPath)

                }else{
                    console.log(`   [DRY-RUN] Would rename: ${qImage} -> Q${questionNumber}.png`);
                }

                entry.qFound = '✅ Found & Renamed';
                renamedCount ++;
                
            }else{
                
                entry.qFound = '❌ Missing from ZIP';
                entry.status = 'WARNING';
                entry.warnings.push(`Missing file: ${qImage}`);
            }
        }else{
            entry.qFound = '⏭️ No Image column';
        }

        if (sImage && sImage.trim() !== ''){
            const oldPath = path.join(extractPath, sImage);
            const newPath = path.join(extractPath, `S${questionNumber}.png`);
            const hashFromFile = extractHashFromFilename(sImage);

            if (hashFromFile && qbgId && hashFromFile !== qbgId) {
                entry.warnings.push(
                    `⚠️ Hash mismatch! Filename hash (${hashFromFile}) does not match QBG ID (${qbgId})`
                );
                entry.status = 'WARNING';
            }

            if (fs.existsSync(oldPath)){

                if(fs.existsSync(newPath) && !dryRun){
                    entry.warnings.push(`⚠️ Target already exists: S${questionNumber}.png (overwriting)`);
                }

                if(!dryRun){
                    fs.renameSync(oldPath, newPath);

                }else{
                    console.log(`   [DRY-RUN] Would rename: ${sImage} -> S${questionNumber}.png`);
                }

                entry.sFound = '✅ Found & Renamed';
                renamedCount ++;

            }else{
                entry.sFound = '❌ Missing from ZIP';
                entry.status = 'WARNING';
                entry.warnings.push(`Missing files: ${sImage}`);

            }
        }else{
            entry.sFound = '⏭️ No image column';
        }

        if (entry.warnings.length > 0 && entry.status === 'OK'){

            entry.status = 'WARNING';
        }
        
        report.push(entry);
    });

    console.log(`✅ Processing complete. ${renamedCount} files renamed.`);

    if(dryRun){
        console.log('⚠️ DRY-RUN MODE: no files were actually renamed.');
    }
    return report;
}

function generateReport(report, outputDir){
    const htmlPath = path.join(outputDir, 'report.html');

    console.log(`📄 Generating HTML report: ${htmlPath}`);

    const rows = report.map(r => {
        const warningText = r.warnings && r.warnings.length > 0 ? r.warnings.join('<br>') : '✅ No issues';

        const rowClass = r.status === 'WARNING' ? 'warn' : '';

        return `<tr class="${rowClass}">
                    <td>${r.qNum}</td>
                    <td>${r.qFound}</td>
                    <td>${r.sFound}</td>
                    <td>${r.status}</td>
                    <td>${warningText}</td>
                </tr>`;
    }).join('');

    const totalRows = report.length;
    const warningRows = report.filter(r => r.status === 'WARNING').length;

    const htmlContent = `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>QBAN - Asset Normalization Report</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            padding: 30px;
            background: #f8f9fa;
            color: #212529;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 12px;
            padding: 30px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.1);
        }
        h1 {
            color: #1a73e8;
            border-bottom: 3px solid #1a73e8;
            padding-bottom: 10px;
        }
        .summary {
            display: flex;
            gap: 30px;
            margin: 20px 0;
            padding: 15px;
            background: #e9ecef;
            border-radius: 8px;
        }
        .summary-item {
            font-size: 1.1rem;
        }
        .summary-item strong {
            font-weight: 700;
            margin-right: 5px;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 20px;
            font-size: 0.95rem;
        }
        th {
            background: #1a73e8;
            color: white;
            padding: 12px 8px;
            text-align: left;
            font-weight: 600;
        }
        td {
            padding: 10px 8px;
            border-bottom: 1px solid #dee2e6;
            vertical-align: top;
        }
        tr:hover {
            background: #f1f3f5;
        }
        .warn {
            background: #fff3cd;
        }
        .warn:hover {
            background: #ffe69c;
        }
        .footer {
            margin-top: 30px;
            font-size: 0.85rem;
            color: #6c757d;
            text-align: center;
            border-top: 1px solid #dee2e6;
            padding-top: 20px;
        }
    </style>
</head>
<body>
<div class="container">
    <h1>📊 Automated Question Bank Asset Normalizer (QBAN)</h1>
    <h3>Validation & Renaming Report</h3>
    
    <div class="summary">
        <div class="summary-item"><strong>Total Questions:</strong> ${totalRows}</div>
        <div class="summary-item"><strong>Warnings / Issues:</strong> ${warningRows}</div>
        <div class="summary-item"><strong>Status:</strong> ${warningRows === 0 ? '✅ All files validated successfully' : '⚠️ Some issues require attention'}</div>
    </div>

    <table>
        <thead>
            <tr>
                <th>Question #</th>
                <th>Question Image</th>
                <th>Solution Image</th>
                <th>Status</th>
                <th>Details / Warnings</th>
            </tr>
        </thead>
        <tbody>
            ${rows}
        </tbody>
    </table>
    <div class="footer">
        Generated by QBAN - Full-Stack Asset Normalization Utility
    </div>
</div>
</body>
</html>`;

    fs.writeFileSync(htmlPath, htmlContent);
    console.log(`✅ HTML report saved: ${htmlPath}`);
    return htmlPath;
}


function createOutputZip(sourceDir, outputDir){
    const zipDest = path.join(outputDir, 'Cleaned_Images.zip');
    console.log(`📦 Cleaned ZIP archive saved: ${zipDest}`);
    const zip = new AdmZip();
    zip.addLocalFolder(sourceDir);
    zip.writeZip(zipDest);
    console.log(`✅ Cleaned ZIP archive saved:  ${zipDest}`);
    return zipDest;
}

function cleanup(tempDir){
    console.log(`📁 Temporary extracted files remain at: ${tempDir}`);
    console.log('   (You can delete this folder manually if you no longer need it.)');
}

async function main(){
    try{
        console.log('================================================================');
        console.log('🚀 QBAN - Automated Question Bank Asset Normalizer');
        console.log('================================================================');

        const cliArgs = parseArgs();
        const dryRun = cliArgs.dryRun !== undefined ? cliArgs.dryRun : false;

        let excelPath = cliArgs.excelPath;
        
        if(!excelPath){
            excelPath = await askQuestion('📁 Enter path to EXCEL file (drag & drop or type: ');
        }

        if(!excelPath){
            console.error('❌ No Excel file provided. EXITING.');
            process.exit(1);
        }
        excelPath = cleanPath(excelPath);
    

        let zipPath = cliArgs.zipPath;

        if (!zipPath) {
                zipPath = await askQuestion('📂 Enter path to ZIP file (drag & drop or type): ');
                
        if (!zipPath) {
            console.error('❌ No ZIP file provided. Exiting.');
            process.exit(1);
        }
        zipPath = cleanPath(zipPath);
    }

    excelPath = path.resolve(excelPath);
    zipPath = path.resolve(zipPath);

    let outputDir = cliArgs.outputDir;

    if(!outputDir){
        outputDir = path.join(process.cwd(), 'QBAN_Output');

    }else{
        outputDir = cleanPath(outputDir);
    }

    outputDir = path.resolve(outputDir);


    console.log('================================================================');
        console.log(`📂 Excel Path     : ${excelPath}`);
        console.log(`📂 ZIP Path       : ${zipPath}`);
        console.log(`📂 Output Dir     : ${outputDir}`);
        console.log(`🔧 Dry-Run Mode   : ${dryRun ? 'ON (no files will be changed)' : 'OFF'}`);
        console.log('================================================================');

    if (!fs.existsSync(excelPath)){
        throw new Error(`Excel file not found: ${excelPath}`);
    }

    if(!fs.existsSync(zipPath)){
        throw new Error(`ZIP file not found: ${zipPath}`);
    }

    if(isDirectory(zipPath)){
       console.error('================================================================'); 
        
       console.error('❌ ERROR: You provided a FOLDER, but this script only accepts .zip files.');
       console.error('📁 The platform provides .zip files. Please use the .zip file directly.');
       console.error('   (You do NOT need to extract it first. Just drag the .zip file.)');
       console.error('================================================================');
       
       process.exit(1);
    
    }

    const fileExt = path.extname(zipPath).toLowerCase();
        if (fileExt !== '.zip') {
            
            console.error('================================================================');
            
            console.error(`❌ ERROR: File must be a .zip file. Received: ${fileExt}`);
            console.error('   Please provide the .zip file from the platform.');
            console.error('================================================================');
            
            
            process.exit(1);
        }

    if(!fs.existsSync(outputDir)){
        fs.mkdirSync(outputDir, {recursive: true});
    }
    
    const extractPath = path.join(outputDir, 'temp_extracted');
    extractZip(zipPath, extractPath);

    const data = readExcel(excelPath);

    const report = processAssets(data, extractPath, dryRun);

    generateReport(report, outputDir);

    if(!dryRun){
        createOutputZip(extractPath, outputDir);

    }else{
        console.log('⚠️ DRY-RUN: Skipped ZIP re-compression.');
    }

    cleanup(extractPath);

    console.log('================================================================');
        console.log('✅ QBAN execution completed successfully!');
        console.log(`📄 Open the report.html file in your browser to review the results.`);
        console.log(`📂 Cleaned files are in: ${outputDir}`);
        console.log('================================================================');

    } catch (error) {
        console.error('================================================================');
        console.error('❌ FATAL ERROR:');
        console.error(error.message);
        console.error(error.stack);
        console.error('================================================================');
        process.exit(1);
    }

}

main();