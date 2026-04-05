import React, { useState, useRef } from 'react';
import { Upload, Download, RefreshCw, Calculator, FileSpreadsheet, AlertCircle, Copy, Check } from 'lucide-react';
import * as xlsx from 'xlsx';
import { processExcelFile, Component } from './lib/excelParser';

export default function App() {
  const [components, setComponents] = useState<Component[]>([]);
  const [values, setValues] = useState<Record<string, number>>({});
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleCopyFormula = (id: string, formula: string) => {
    navigator.clipboard.writeText(formula);
    setCopiedId(id);
    setTimeout(() => setCopiedId(null), 2000);
  };

  const processFile = async (file: File) => {
    setLoading(true);
    setError(null);

    try {
      const parsedComponents = await processExcelFile(file);
      
      // Initialize values
      const initialValues: Record<string, number> = {};
      parsedComponents.forEach((comp: Component) => {
        initialValues[comp.name] = comp.value;
      });

      setComponents(parsedComponents);
      setValues(initialValues);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'An error occurred');
    } finally {
      setLoading(false);
      if (fileInputRef.current) {
        fileInputRef.current.value = '';
      }
    }
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) processFile(file);
  };

  const onDragOver = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const onDragLeave = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const onDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    if (loading) return;
    const file = e.dataTransfer.files?.[0];
    if (file) processFile(file);
  };

  const evaluateCustomFormula = (formula: string, currentValues: Record<string, number>): number => {
    if (!formula) return 0;
    let jsExpr = formula;

    // Replace variables
    const sortedKeys = Object.keys(currentValues).sort((a, b) => b.length - a.length);
    sortedKeys.forEach(key => {
      const escapedKey = key.replace(/[-[\]{}()*+?.,\\^$|#\s]/g, '\\$&');
      jsExpr = jsExpr.replace(new RegExp(escapedKey, 'g'), currentValues[key]?.toString() || '0');
    });

    // Replace CASE WHEN ... THEN ... ELSE ... END
    let safety = 0;
    while (jsExpr.includes('CASE WHEN') && safety < 100) {
      safety++;
      jsExpr = jsExpr.replace(/CASE WHEN (.*?) THEN (.*?) ELSE (.*?) END/g, '($1) ? ($2) : ($3)');
    }

    // Replace Excel operators
    jsExpr = jsExpr.replace(/(?<![<>=!])=(?![=])/g, '===');
    jsExpr = jsExpr.replace(/<===/g, '<=');
    jsExpr = jsExpr.replace(/>===/g, '>=');
    jsExpr = jsExpr.replace(/<>|Not ===/g, '!==');
    jsExpr = jsExpr.replace(/ And /gi, ' && ');
    jsExpr = jsExpr.replace(/ Or /gi, ' || ');

    // Replace percentages (e.g. 30%, 5.5%)
    jsExpr = jsExpr.replace(/(\d+(?:\.\d+)?)\s*%/g, '($1/100)');

    try {
      // Provide common Excel functions
      const SUM = (...args: number[]) => args.reduce((a, b) => Number(a) + Number(b), 0);
      const MAX = (...args: number[]) => Math.max(...args.map(Number));
      const MIN = (...args: number[]) => Math.min(...args.map(Number));
      const ROUND = (num: number, digits: number = 0) => {
        const factor = Math.pow(10, digits);
        return Math.round(Number(num) * factor) / factor;
      };

      // eslint-disable-next-line no-new-func
      const result = new Function('SUM', 'MAX', 'MIN', 'ROUND', `return ${jsExpr}`)(SUM, MAX, MIN, ROUND);
      return isNaN(result) ? 0 : Number(result.toFixed(2));
    } catch (e) {
      console.error("Eval error", jsExpr, e);
      return 0;
    }
  };

  const handleValueChange = (name: string, newValue: number) => {
    const newValues = { ...values, [name]: newValue };
    setValues(newValues);
  };

  const recalculate = () => {
    const updatedComponents = [...components];
    const sorted = [...updatedComponents].sort((a, b) => {
      const orderA = a.sortOrder ?? -1;
      const orderB = b.sortOrder ?? -1;
      return orderA - orderB;
    });
    const currentValues = { ...values };

    sorted.forEach(comp => {
      if (comp.customFormula) {
        const calculated = evaluateCustomFormula(comp.customFormula, currentValues);
        currentValues[comp.name] = calculated;
        
        // Update the component value in the array
        const index = updatedComponents.findIndex(c => c.name === comp.name);
        if (index !== -1) {
          updatedComponents[index].value = calculated;
        }
      }
    });

    setComponents(updatedComponents);
    setValues(currentValues);
  };

  const resetValues = () => {
    const initialValues: Record<string, number> = {};
    components.forEach((comp: Component) => {
      // If it's a base component (no formula), we might want to reset to 0 or keep it.
      // Let's just reset everything to 0 and recalculate.
      initialValues[comp.name] = 0;
    });
    setValues(initialValues);
    
    const updatedComponents = components.map(c => ({ ...c, value: 0 }));
    setComponents(updatedComponents);
  };

  const handleNewFitment = () => {
    setComponents([]);
    setValues({});
    setError(null);
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  const downloadExcel = () => {
    const data = components.map(c => ({
      'Component Name': c.name,
      'Value': c.value,
      'Formula': c.customFormula,
      'Sort Order': c.sortOrder !== null ? c.sortOrder : '-',
      'Display Order': c.displayOrder !== null ? c.displayOrder : '-'
    }));

    const ws = xlsx.utils.json_to_sheet(data);
    const wb = xlsx.utils.book_new();
    xlsx.utils.book_append_sheet(wb, ws, "Salary Fitment");
    xlsx.writeFile(wb, "Salary_Fitment_Output.xlsx");
  };

  return (
    <div className="min-h-screen bg-green-50 p-4 md:p-8 font-sans text-gray-800">
      <div className="max-w-6xl mx-auto bg-white rounded-2xl shadow-xl overflow-hidden">
        {/* Header */}
        <div className="bg-green-700 p-6 text-white flex items-center justify-between">
          <div className="flex items-center space-x-3">
            <Calculator className="w-8 h-8" />
            <h1 className="text-2xl md:text-3xl font-bold tracking-tight">Salary Fitment Analyzer</h1>
          </div>
        </div>

        <div className="p-6 md:p-8">
          {/* Actions */}
          <div className="flex flex-wrap gap-3 mb-6">
            {components.length === 0 && (
              <div 
                className={`w-full border-2 border-dashed rounded-xl p-10 text-center transition-colors ${
                  loading ? 'opacity-50 cursor-not-allowed border-gray-300 bg-gray-50' : 
                  isDragging ? 'border-green-500 bg-green-50 cursor-pointer' : 'border-gray-300 hover:border-green-400 hover:bg-gray-50 cursor-pointer'
                }`}
                onClick={() => !loading && fileInputRef.current?.click()}
                onDragOver={onDragOver}
                onDragLeave={onDragLeave}
                onDrop={onDrop}
              >
                <div className="flex flex-col items-center justify-center space-y-4">
                  <div className={`p-4 rounded-full ${isDragging ? 'bg-green-100 text-green-600' : 'bg-gray-100 text-gray-500'}`}>
                    <Upload className="w-8 h-8" />
                  </div>
                  <div>
                    <p className="text-lg font-medium text-gray-700">
                      {loading ? 'Processing...' : 'Drag and drop your Excel file here'}
                    </p>
                    <p className="text-sm text-gray-500 mt-1">or click to browse from your computer</p>
                  </div>
                </div>
              </div>
            )}
            <input
              type="file"
              ref={fileInputRef}
              onChange={handleFileUpload}
              accept=".xlsx, .xls"
              className="hidden"
            />

            {components.length > 0 && (
              <>
                <button
                  onClick={handleNewFitment}
                  className="flex items-center space-x-2 bg-green-600 hover:bg-green-700 text-white px-4 py-2 rounded-md text-sm font-medium transition-colors"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  <span>New Fitment</span>
                </button>

                <button
                  onClick={recalculate}
                  className="flex items-center space-x-2 bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-md text-sm font-medium transition-colors"
                >
                  <RefreshCw className="w-4 h-4" />
                  <span>Recalculate</span>
                </button>
                
                <button
                  onClick={resetValues}
                  className="flex items-center space-x-2 bg-gray-200 hover:bg-gray-300 text-gray-700 px-4 py-2 rounded-md text-sm font-medium transition-colors"
                >
                  <span>Reset</span>
                </button>

                <button
                  onClick={downloadExcel}
                  className="flex items-center space-x-2 bg-green-100 hover:bg-green-200 text-green-800 px-4 py-2 rounded-md text-sm font-medium transition-colors ml-auto"
                >
                  <Download className="w-4 h-4" />
                  <span>Download Output</span>
                </button>
              </>
            )}
          </div>

          {error === 'THIRD_PARTY_COOKIE_BLOCKED' ? (
            <div className="mb-6 p-5 bg-orange-50 border border-orange-200 rounded-xl flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 text-orange-800 shadow-sm">
              <div className="flex items-start space-x-3">
                <AlertCircle className="w-6 h-6 flex-shrink-0 text-orange-500 mt-0.5" />
                <div>
                  <h3 className="font-bold text-lg">Authentication Required</h3>
                  <p className="text-sm mt-1 text-orange-700">
                    Your browser is blocking third-party cookies, preventing file uploads in this preview environment.
                  </p>
                </div>
              </div>
              <button 
                onClick={() => window.open(window.location.href, '_blank')}
                className="whitespace-nowrap bg-orange-600 hover:bg-orange-700 text-white font-medium py-2 px-5 rounded-lg transition-colors shadow-sm"
              >
                Open in New Tab
              </button>
            </div>
          ) : error ? (
            <div className="mb-6 p-4 bg-red-50 border border-red-200 rounded-lg flex items-start space-x-3 text-red-700">
              <AlertCircle className="w-5 h-5 flex-shrink-0 mt-0.5" />
              <div>
                <h3 className="font-medium">Error processing file</h3>
                <p className="text-sm mt-1">{error}</p>
              </div>
            </div>
          ) : null}

          {/* Empty State */}
          {components.length === 0 && !loading && !error && (
            <div className="text-center py-16 px-4 border-2 border-dashed border-green-200 rounded-xl bg-green-50/50">
              <FileSpreadsheet className="w-16 h-16 text-green-300 mx-auto mb-4" />
              <h3 className="text-xl font-semibold text-green-800 mb-2">No Data Loaded</h3>
              <p className="text-green-600 max-w-md mx-auto">
                Upload an Excel file containing your salary structure. The system will analyze formulas, generate component-based rules, and calculate sort orders automatically.
              </p>
            </div>
          )}

          {/* Data Table */}
          {components.length > 0 && (
            <div className="overflow-x-auto border border-gray-200 rounded-xl shadow-sm">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-gray-50 border-b border-gray-200">
                    <th className="p-4 font-semibold text-gray-600 text-sm">Display Order</th>
                    <th className="p-4 font-semibold text-gray-600 text-sm">Component Name</th>
                    <th className="p-4 font-semibold text-gray-600 text-sm">Value</th>
                    <th className="p-4 font-semibold text-gray-600 text-sm">Generated Formula</th>
                    <th className="p-4 font-semibold text-gray-600 text-sm">Sort Order</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-gray-100">
                  {components.map((comp) => (
                    <tr key={comp.id} className="hover:bg-green-50/30 transition-colors">
                      <td className="p-4 text-gray-500 text-sm">{comp.displayOrder !== null ? comp.displayOrder : '-'}</td>
                      <td className="p-4 font-medium text-gray-800">{comp.name}</td>
                      <td className="p-4">
                        {!comp.customFormula ? (
                          <input
                            type="number"
                            value={values[comp.name] || 0}
                            onChange={(e) => handleValueChange(comp.name, parseFloat(e.target.value) || 0)}
                            className="w-32 px-3 py-1.5 border border-green-300 rounded-md focus:ring-2 focus:ring-green-500 focus:border-green-500 outline-none transition-all"
                          />
                        ) : (
                          <span className="font-semibold text-green-700">
                            {values[comp.name]?.toLocaleString() || 0}
                          </span>
                        )}
                      </td>
                      <td className="p-4">
                        {comp.customFormula ? (
                          <div className="flex items-center space-x-2">
                            <code className="px-2 py-1 bg-gray-100 text-black rounded text-sm break-all">
                              {comp.customFormula}
                            </code>
                            <button
                              onClick={() => handleCopyFormula(comp.id, comp.customFormula)}
                              className="p-1.5 text-gray-400 hover:text-green-600 hover:bg-green-50 rounded transition-colors"
                              title="Copy formula"
                            >
                              {copiedId === comp.id ? (
                                <Check className="w-4 h-4 text-green-600" />
                              ) : (
                                <Copy className="w-4 h-4" />
                              )}
                            </button>
                          </div>
                        ) : (
                          <span className="text-gray-400 text-sm italic">Base Value</span>
                        )}
                      </td>
                      <td className="p-4 text-gray-500 text-sm">
                        {comp.sortOrder !== null ? (
                          <span className="inline-flex items-center justify-center px-2.5 py-1 rounded-full bg-green-100 text-green-800 font-medium">
                            {comp.sortOrder}
                          </span>
                        ) : (
                          <span className="text-gray-400">-</span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

