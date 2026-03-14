import React, { useState } from 'react';
import * as XLSX from 'xlsx';

interface FileData {
  fileName: string;
  date: string;
  data: any[];
}

interface ProcessedData {
  skuCode: string;
  [date: string]: number | string;
  recent7Days: number;
  recent14Days: number;
  recent30Days: number;
}

function App() {
  const [files, setFiles] = useState<FileData[]>([]);
  const [processedData, setProcessedData] = useState<ProcessedData[]>([]);
  const [dates, setDates] = useState<string[]>([]);
  const [endDate, setEndDate] = useState<Date>(new Date());

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const uploadedFiles = e.target.files;
    if (!uploadedFiles) return;

    const newFiles: FileData[] = [];
    const newDates: string[] = [];

    Array.from(uploadedFiles).forEach(file => {
      const reader = new FileReader();
      reader.onload = (event) => {
        const data = event.target?.result;
        if (!data) return;

        const workbook = XLSX.read(data, { type: 'binary' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet);

        // 提取订单创建时间（取第一个非空值）
        let date = '';
        for (const row of jsonData) {
          const typedRow = row as { [key: string]: any };
          if (typedRow['订单创建时间']) {
            date = typedRow['订单创建时间'];
            break;
          }
        }

        newFiles.push({ fileName: file.name, date, data: jsonData });
        newDates.push(date);

        if (newFiles.length === uploadedFiles.length) {
          setFiles([...files, ...newFiles]);
          setDates([...dates, ...newDates]);
          processData([...files, ...newFiles]);
        }
      };
      reader.readAsBinaryString(file);
    });
  };

  const processData = (allFiles: FileData[]) => {
    const skuMap = new Map<string, ProcessedData>();
    const endDateTime = endDate.getTime();

    allFiles.forEach(file => {
      const { date, data } = file;
      data.forEach(row => {
        const typedRow = row as { [key: string]: any };
        const skuCode = typedRow['SKU货号'] || '';
        const quantity = Number(typedRow['应履约件数']) || 0;

        if (skuCode) {
          if (!skuMap.has(skuCode)) {
            skuMap.set(skuCode, { 
              skuCode, 
              recent7Days: 0, 
              recent14Days: 0, 
              recent30Days: 0 
            });
          }
          const skuData = skuMap.get(skuCode)!;
          // 如果该日期已有值，则累加数量
          if (skuData[date]) {
            skuData[date] = Number(skuData[date]) + quantity;
          } else {
            skuData[date] = quantity;
          }
        }
      });
    });

    // 计算近7天、近14天、近1个月的应履约件数
    skuMap.forEach((skuData) => {
      const dateKeys = Object.keys(skuData).filter(key => key !== 'skuCode' && key !== 'recent7Days' && key !== 'recent14Days' && key !== 'recent30Days');
      
      dateKeys.forEach(dateStr => {
        const orderDate = new Date(dateStr);
        const orderDateTime = orderDate.getTime();
        const timeDiff = endDateTime - orderDateTime;
        const daysDiff = Math.floor(timeDiff / (1000 * 60 * 60 * 24));
        const quantity = Number(skuData[dateStr]);

        // 近7天：包含结束时间，往前数7天（0-7天）
        if (daysDiff >= 0 && daysDiff <= 7) {
          skuData.recent7Days += quantity;
        }
        // 近14天：包含结束时间，往前数14天（0-14天）
        if (daysDiff >= 0 && daysDiff <= 14) {
          skuData.recent14Days += quantity;
        }
        // 近1个月：包含结束时间，往前数30天（0-30天）
        if (daysDiff >= 0 && daysDiff <= 30) {
          skuData.recent30Days += quantity;
        }
      });
    });

    const result = Array.from(skuMap.values());
    setProcessedData(result);
  };

  const handleExport = () => {
    if (processedData.length === 0) return;

    const exportData = processedData.map(item => {
      const row: any = { 'SKU货号': item.skuCode };
      dates.forEach(date => {
        row[date] = item[date] || 0;
      });
      row['近7天应履约件数'] = item.recent7Days;
      row['近14天应履约件数'] = item.recent14Days;
      row['近1个月应履约件数'] = item.recent30Days;
      return row;
    });

    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, '汇总数据');
    XLSX.writeFile(workbook, '汇总数据.xlsx');
  };

  const handleClear = () => {
    setFiles([]);
    setProcessedData([]);
    setDates([]);
  };

  return (
    <div style={{ maxWidth: '1200px', margin: '0 auto', padding: '20px' }}>
      <h1 style={{ textAlign: 'center' }}>XLSX文件处理工具</h1>
      
      <div style={{ marginBottom: '20px' }}>
        <input 
          type="file" 
          multiple 
          accept=".xlsx" 
          onChange={handleFileUpload}
          style={{ marginRight: '10px' }}
        />
        <button 
          onClick={handleClear}
          style={{ 
            padding: '5px 10px', 
            backgroundColor: '#f44336', 
            color: 'white', 
            border: 'none', 
            borderRadius: '4px', 
            cursor: 'pointer',
            marginRight: '10px'
          }}
        >
          清空
        </button>
        <div style={{ display: 'inline-block', marginLeft: '10px' }}>
          <label style={{ marginRight: '5px' }}>结束时间：</label>
          <input 
            type="datetime-local" 
            value={endDate.toISOString().slice(0, 16)} 
            onChange={(e) => setEndDate(new Date(e.target.value))}
            style={{ marginRight: '5px' }}
          />
          <button 
            onClick={() => processData(files)}
            style={{ 
              padding: '5px 10px', 
              backgroundColor: '#2196F3', 
              color: 'white', 
              border: 'none', 
              borderRadius: '4px', 
              cursor: 'pointer'
            }}
          >
            应用
          </button>
        </div>
      </div>

      {files.length > 0 && (
        <div style={{ marginBottom: '20px' }}>
          <h3>已上传文件：</h3>
          <ul>
            {files.map((file, index) => (
              <li key={index}>
                {file.fileName} - 订单创建时间: {file.date}
              </li>
            ))}
          </ul>
        </div>
      )}

      {processedData.length > 0 && (
        <div style={{ marginBottom: '20px' }}>
          <button 
            onClick={handleExport}
            style={{ 
              padding: '8px 16px', 
              backgroundColor: '#4CAF50', 
              color: 'white', 
              border: 'none', 
              borderRadius: '4px', 
              cursor: 'pointer',
              marginBottom: '10px'
            }}
          >
            导出为XLSX
          </button>

          <div style={{ overflowX: 'auto' }}>
            <table style={{ borderCollapse: 'collapse', width: '100%' }}>
              <thead>
                <tr style={{ backgroundColor: '#f2f2f2' }}>
                  <th style={{ border: '1px solid #ddd', padding: '8px' }}>SKU货号</th>
                  {dates.map((date, index) => (
                    <th key={index} style={{ border: '1px solid #ddd', padding: '8px' }}>{date}</th>
                  ))}
                  <th style={{ border: '1px solid #ddd', padding: '8px' }}>近7天应履约件数</th>
                  <th style={{ border: '1px solid #ddd', padding: '8px' }}>近14天应履约件数</th>
                  <th style={{ border: '1px solid #ddd', padding: '8px' }}>近1个月应履约件数</th>
                </tr>
              </thead>
              <tbody>
                {processedData.map((item, index) => (
                  <tr key={index}>
                    <td style={{ border: '1px solid #ddd', padding: '8px' }}>{item.skuCode}</td>
                    {dates.map((date, dateIndex) => (
                      <td key={dateIndex} style={{ border: '1px solid #ddd', padding: '8px', textAlign: 'center' }}>
                        {item[date] || 0}
                      </td>
                    ))}
                    <td style={{ border: '1px solid #ddd', padding: '8px', textAlign: 'center' }}>{item.recent7Days}</td>
                    <td style={{ border: '1px solid #ddd', padding: '8px', textAlign: 'center' }}>{item.recent14Days}</td>
                    <td style={{ border: '1px solid #ddd', padding: '8px', textAlign: 'center' }}>{item.recent30Days}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {processedData.length === 0 && files.length > 0 && (
        <div style={{ textAlign: 'center', color: '#666' }}>
          正在处理数据...
        </div>
      )}

      {processedData.length === 0 && files.length === 0 && (
        <div style={{ textAlign: 'center', color: '#666', marginTop: '50px' }}>
          请上传XLSX文件
        </div>
      )}
    </div>
  );
}

export default App;