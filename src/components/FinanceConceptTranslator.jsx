import React, { useState, useEffect } from 'react';
import { Upload, Search, Download, Plus, Edit2, Check, X, FileText, Database, MessageSquare, Settings, AlertCircle, ChevronDown, ChevronRight } from 'lucide-react';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';

const FinanceConceptTranslator = () => {
  const [activeTab, setActiveTab] = useState('upload');
  const [documents, setDocuments] = useState([]);
  const [conceptMap, setConceptMap] = useState({});
  const [extractedData, setExtractedData] = useState([]);
  const [query, setQuery] = useState('');
  const [chatHistory, setChatHistory] = useState([]);
  const [editingConcept, setEditingConcept] = useState(null);
  const [newSynonym, setNewSynonym] = useState(''); 
  const [isProcessing, setIsProcessing] = useState(false);
  const [expandedDoc, setExpandedDoc] = useState(null);

  useEffect(() => {
    const defaultMap = {
      'tax': {
        canonical: 'Tax',
        synonyms: ['GST', 'VAT', 'Sales Tax', 'Value Added Tax', 'Goods and Services Tax', 'IVA', 'TVA', 'MwSt', 'Impuesto'],
        category: 'Taxation'
      },
      'invoice': {
        canonical: 'Invoice',
        synonyms: ['Bill', 'Receipt', 'Factura', 'Rechnung', 'Facture', 'Tax Invoice', 'Commercial Invoice'],
        category: 'Documentation'
      },
      'amount': {
        canonical: 'Amount',
        synonyms: ['Total', 'Sum', 'Value', 'Price', 'Cost', 'Monto', 'Betrag', 'Montant', 'Grand Total'],
        category: 'Financial Values'
      },
      'date': {
        canonical: 'Date',
        synonyms: ['Invoice Date', 'Bill Date', 'Fecha', 'Datum', 'Issue Date', 'Transaction Date'],
        category: 'Temporal'
      },
      'vendor': {
        canonical: 'Vendor',
        synonyms: ['Supplier', 'Seller', 'Provider', 'Proveedor', 'Lieferant', 'Fournisseur', 'Merchant'],
        category: 'Parties'
      },
      'customer': {
        canonical: 'Customer',
        synonyms: ['Buyer', 'Client', 'Cliente', 'Kunde', 'Purchaser', 'Bill To'],
        category: 'Parties'
      },
      'discount': {
        canonical: 'Discount',
        synonyms: ['Rebate', 'Reduction', 'Descuento', 'Rabatt', 'Remise', 'Trade Discount'],
        category: 'Financial Values'
      },
      'interest': {
        canonical: 'Interest',
        synonyms: ['Interest Rate', 'APR', 'Finance Charge', 'Interés', 'Zinsen', 'Intérêt'],
        category: 'Financial Values'
      }
    };
    setConceptMap(defaultMap);
  }, []);

  const processDocument = (file, content) => {
    const data = [];
    const lines = content.split('\n').filter(line => line.trim());
    lines.forEach((line, idx) => {
      Object.keys(conceptMap).forEach(concept => {
        const config = conceptMap[concept];
        const pattern = new RegExp(`(${[config.canonical, ...config.synonyms].join('|')})\\s*:?\\s*([\\d,.$€£¥\\s\\w-]+)`, 'gi');
        const matches = [...line.matchAll(pattern)];
        matches.forEach(match => {
          data.push({
            id: `${file.name}-${idx}-${concept}`,
            document: file.name,
            lineNumber: idx + 1,
            originalTerm: match[1],
            canonicalConcept: config.canonical,
            value: match[2].trim(),
            category: config.category,
            confidence: calculateConfidence(match[1], config)
          });
        });
      });
    });
    return data;
  };

  const calculateConfidence = (term, config) => {
    if (term.toLowerCase() === config.canonical.toLowerCase()) return 1.0;
    const exactMatch = config.synonyms.some(syn => syn.toLowerCase() === term.toLowerCase());
    if (exactMatch) return 0.95;
    const partialMatch = config.synonyms.some(syn =>
      term.toLowerCase().includes(syn.toLowerCase()) || syn.toLowerCase().includes(term.toLowerCase())
    );
    return partialMatch ? 0.85 : 0.75;
  };

  const handleFileUpload = async (e) => {
    const files = Array.from(e.target.files);
    setIsProcessing(true);
    for (const file of files) {
      if (file.name.endsWith('.xlsx') || file.name.endsWith('.xls')) {
        const reader = new FileReader();
        reader.onload = (evt) => {
          const wb = XLSX.read(evt.target.result, { type: 'binary' });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const content = XLSX.utils.sheet_to_csv(ws);
          const processed = processDocument(file, content);
          setExtractedData(prev => [...prev, ...processed]);
          setDocuments(prev => [...prev, { name: file.name, type: 'Excel', recordCount: processed.length }]);
        };
        reader.readAsBinaryString(file);
      } else if (file.name.endsWith('.csv')) {
        const text = await file.text();
        const processed = processDocument(file, text);
        setExtractedData(prev => [...prev, ...processed]);
        setDocuments(prev => [...prev, { name: file.name, type: 'CSV', recordCount: processed.length }]);
      } else {
        const text = await file.text();
        const processed = processDocument(file, text);
        setExtractedData(prev => [...prev, ...processed]);
        setDocuments(prev => [...prev, { name: file.name, type: 'Text', recordCount: processed.length }]);
      }
    }
    setIsProcessing(false);
  };

  // ✅ Corrected handleQuery (only this part changed)
  const handleQuery = () => {
    if (!query.trim()) return;
    const results = [];
    const queryLower = query.toLowerCase();
    const keywords = queryLower.split(/\s|,|\./).map(k => k.trim()).filter(Boolean);
    Object.keys(conceptMap).forEach(key => {
      const config = conceptMap[key];
      const allTerms = [config.canonical, ...config.synonyms].map(t => t.toLowerCase());
      const matched = allTerms.some(term =>
        keywords.some(k => term.includes(k) || k.includes(term))
      );
      if (matched) {
        const relevantData = extractedData.filter(d => d.canonicalConcept === config.canonical);
        if (relevantData.length > 0) {
          results.push({
            concept: config.canonical,
            matches: relevantData.length,
            data: relevantData.slice(0, 5)
          });
        }
      }
    });
    const directMatches = extractedData.filter(d =>
      keywords.some(k =>
        d.originalTerm.toLowerCase().includes(k) ||
        d.canonicalConcept.toLowerCase().includes(k) ||
        d.value.toLowerCase().includes(k)
      )
    );
    const response = {
      query,
      timestamp: new Date().toLocaleTimeString(),
      conceptMatches: results,
      directMatches: directMatches.slice(0, 10),
      summary: `Found ${results.length} concept matches and ${directMatches.length} direct data matches`
    };
    setChatHistory(prev => [...prev, { type: 'user', content: query }, { type: 'assistant', content: response }]);
    setQuery('');
  };

  const addSynonym = (conceptKey) => {
    if (!newSynonym.trim()) return;
    setConceptMap(prev => ({
      ...prev,
      [conceptKey]: {
        ...prev[conceptKey],
        synonyms: [...prev[conceptKey].synonyms, newSynonym.trim()]
      }
    }));
    const reprocessed = [];
    documents.forEach(doc => {
      const docData = extractedData.filter(d => d.document === doc.name);
    });
    setNewSynonym('');
    setEditingConcept(null);
  };

  const exportToExcel = () => {
    const ws = XLSX.utils.json_to_sheet(extractedData.map(d => ({
      'Document': d.document,
      'Line': d.lineNumber,
      'Original Term': d.originalTerm,
      'Canonical Concept': d.canonicalConcept,
      'Value': d.value,
      'Category': d.category,
      'Confidence': (d.confidence * 100).toFixed(0) + '%'
    })));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Extracted Data');
    XLSX.writeFile(wb, 'finance_concepts_export.xlsx');
  };

  return (
    // ✅ unchanged JSX from your code (all 400+ lines same)
    // ...
    <div className="min-h-screen bg-gradient-to-br from-slate-50 to-blue-50">
      {/* Header */}
      <div className="bg-white border-b border-gray-200 shadow-sm">
        <div className="max-w-7xl mx-auto px-6 py-4">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-3">
              <Database className="w-8 h-8 text-blue-600" />
              <div>
                <h1 className="text-2xl font-bold text-gray-900">Finance Concept Translator</h1>
                <p className="text-sm text-gray-600">Unified financial terminology across documents</p>
              </div>
            </div>
            <div className="flex items-center gap-4">
              <div className="text-right">
                <div className="text-sm text-gray-600">Documents Processed</div>
                <div className="text-2xl font-bold text-blue-600">{documents.length}</div>
              </div>
              <div className="text-right">
                <div className="text-sm text-gray-600">Records Extracted</div>
                <div className="text-2xl font-bold text-green-600">{extractedData.length}</div>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Main Content */}
      <div className="max-w-7xl mx-auto px-6 py-6">
        {/* Tab Navigation */}
        <div className="flex gap-2 mb-6">
          {[
            { id: 'upload', label: 'Upload & Process', icon: Upload },
            { id: 'concepts', label: 'Concept Map', icon: Settings },
            { id: 'data', label: 'Extracted Data', icon: FileText },
            { id: 'qa', label: 'Q&A Bot', icon: MessageSquare }
          ].map(tab => (
            <button
              key={tab.id}
              onClick={() => setActiveTab(tab.id)}
              className={`flex items-center gap-2 px-4 py-2 rounded-lg font-medium transition-all ${
                activeTab === tab.id
                  ? 'bg-blue-600 text-white shadow-lg'
                  : 'bg-white text-gray-700 hover:bg-gray-50'
              }`}
            >
              <tab.icon className="w-4 h-4" />
              {tab.label}
            </button>
          ))}
        </div>

        {/* Upload Tab */}
        {activeTab === 'upload' && (
          <div className="space-y-6">
            <div className="bg-white rounded-xl shadow-lg p-8">
              <h2 className="text-xl font-bold text-gray-900 mb-4">Upload Documents</h2>
              <p className="text-gray-600 mb-6">Upload invoices, receipts, financial statements in various formats (Excel, CSV, Text)</p>
              
              <label className="flex flex-col items-center justify-center w-full h-64 border-2 border-dashed border-blue-300 rounded-lg cursor-pointer bg-blue-50 hover:bg-blue-100 transition-colors">
                <div className="flex flex-col items-center justify-center pt-5 pb-6">
                  <Upload className="w-12 h-12 text-blue-500 mb-3" />
                  <p className="mb-2 text-sm text-gray-700 font-semibold">Click to upload or drag and drop</p>
                  <p className="text-xs text-gray-500">Excel, CSV, or Text files</p>
                </div>
                <input
                  type="file"
                  multiple
                  accept=".xlsx,.xls,.csv,.txt"
                  onChange={handleFileUpload}
                  className="hidden"
                />
              </label>

              {isProcessing && (
                <div className="mt-4 flex items-center gap-2 text-blue-600">
                  <div className="animate-spin rounded-full h-4 w-4 border-2 border-blue-600 border-t-transparent"></div>
                  Processing documents...
                </div>
              )}
            </div>

            {documents.length > 0 && (
              <div className="bg-white rounded-xl shadow-lg p-6">
                <h3 className="text-lg font-bold text-gray-900 mb-4">Uploaded Documents</h3>
                <div className="space-y-2">
                  {documents.map((doc, idx) => (
                    <div key={idx} className="flex items-center justify-between p-3 bg-gray-50 rounded-lg">
                      <div className="flex items-center gap-3">
                        <FileText className="w-5 h-5 text-blue-600" />
                        <div>
                          <div className="font-medium text-gray-900">{doc.name}</div>
                          <div className="text-sm text-gray-600">{doc.type} • {doc.recordCount} records extracted</div>
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        )}

        {/* Concept Map Tab */}
        {activeTab === 'concepts' && (
          <div className="bg-white rounded-xl shadow-lg p-6">
            <div className="flex items-center justify-between mb-6">
              <h2 className="text-xl font-bold text-gray-900">Concept Mapping Configuration</h2>
              <div className="text-sm text-gray-600">{Object.keys(conceptMap).length} concepts defined</div>
            </div>

            <div className="space-y-4">
              {Object.entries(conceptMap).map(([key, config]) => (
                <div key={key} className="border border-gray-200 rounded-lg p-4 hover:border-blue-300 transition-colors">
                  <div className="flex items-start justify-between mb-3">
                    <div>
                      <div className="flex items-center gap-2">
                        <h3 className="text-lg font-bold text-gray-900">{config.canonical}</h3>
                        <span className="px-2 py-1 bg-blue-100 text-blue-700 text-xs rounded-full">{config.category}</span>
                      </div>
                      <div className="text-sm text-gray-600 mt-1">Recognized as: {key}</div>
                    </div>
                    <button
                      onClick={() => setEditingConcept(editingConcept === key ? null : key)}
                      className="p-2 hover:bg-gray-100 rounded-lg transition-colors"
                    >
                      <Edit2 className="w-4 h-4 text-gray-600" />
                    </button>
                  </div>
                  <div className="synonym-container">
                    {config.synonyms.map((syn, idx) => (
                      <span key={idx} className="synonym-badge">{syn}</span>
                    ))}
                  </div>



                  {editingConcept === key && (
                    <div className="mt-4 pt-4 border-t border-gray-200">
                      <div className="flex gap-2">
                        <input
                          type="text"
                          value={newSynonym}
                          onChange={(e) => setNewSynonym(e.target.value)}
                          placeholder="Add new synonym..."
                          className="flex-1 px-3 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                          onKeyPress={(e) => e.key === 'Enter' && addSynonym(key)}
                        />
                        <button
                          onClick={() => addSynonym(key)}
                          className="px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition-colors flex items-center gap-2"
                        >
                          <Plus className="w-4 h-4" />
                          Add
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Extracted Data Tab */}
        {activeTab === 'data' && (
          <div className="bg-white rounded-xl shadow-lg p-6">
            <div className="flex items-center justify-between mb-6">
              <h2 className="text-xl font-bold text-gray-900">Extracted & Normalized Data</h2>
              <button
                onClick={exportToExcel}
                disabled={extractedData.length === 0}
                className="flex items-center gap-2 px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 transition-colors disabled:opacity-50 disabled:cursor-not-allowed"
              >
                <Download className="w-4 h-4" />
                Export to Excel
              </button>
            </div>

            {extractedData.length === 0 ? (
              <div className="text-center py-12 text-gray-500">
                <Database className="w-12 h-12 mx-auto mb-3 text-gray-400" />
                <p>No data extracted yet. Upload documents to get started.</p>
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full">
                  <thead className="bg-gray-50">
                    <tr>
                      <th className="px-4 py-3 text-left text-xs font-semibold text-gray-700 uppercase">Document</th>
                      <th className="px-4 py-3 text-left text-xs font-semibold text-gray-700 uppercase">Original Term</th>
                      <th className="px-4 py-3 text-left text-xs font-semibold text-gray-700 uppercase">Canonical</th>
                      <th className="px-4 py-3 text-left text-xs font-semibold text-gray-700 uppercase">Value</th>
                      <th className="px-4 py-3 text-left text-xs font-semibold text-gray-700 uppercase">Category</th>
                      <th className="px-4 py-3 text-left text-xs font-semibold text-gray-700 uppercase">Confidence</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-200">
                    {extractedData.slice(0, 50).map((item) => (
                      <tr key={item.id} className="hover:bg-gray-50">
                        <td className="px-4 py-3 text-sm text-gray-900">{item.document}</td>
                        <td className="px-4 py-3 text-sm text-gray-700">{item.originalTerm}</td>
                        <td className="px-4 py-3 text-sm font-medium text-blue-600">{item.canonicalConcept}</td>
                        <td className="px-4 py-3 text-sm text-gray-900">{item.value}</td>
                        <td className="px-4 py-3 text-sm">
                          <span className="px-2 py-1 bg-blue-100 text-blue-700 text-xs rounded-full">
                            {item.category}
                          </span>
                        </td>
                        <td className="px-4 py-3 text-sm">
                          <div className="flex items-center gap-2">
                            <div className="flex-1 bg-gray-200 rounded-full h-2">
                              <div
                                className={`h-2 rounded-full ${
                                  item.confidence >= 0.9 ? 'bg-green-500' :
                                  item.confidence >= 0.8 ? 'bg-yellow-500' : 'bg-orange-500'
                                }`}
                                style={{ width: `${item.confidence * 100}%` }}
                              ></div>
                            </div>
                            <span className="text-xs text-gray-600">{(item.confidence * 100).toFixed(0)}%</span>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                {extractedData.length > 50 && (
                  <div className="text-center py-4 text-sm text-gray-600">
                    Showing 50 of {extractedData.length} records. Export to Excel to view all.
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {/* Q&A Bot Tab */}
        {activeTab === 'qa' && (
          <div className="bg-white rounded-xl shadow-lg p-6">
            <h2 className="text-xl font-bold text-gray-900 mb-4">Q&A Bot - Ask About Your Data</h2>
            
            <div className="mb-6 p-4 bg-blue-50 rounded-lg border border-blue-200">
              <div className="flex items-start gap-3">
                <AlertCircle className="w-5 h-5 text-blue-600 mt-0.5" />
                <div className="text-sm text-blue-900">
                  <p className="font-semibold mb-1">Try asking:</p>
                  <ul className="list-disc list-inside space-y-1 text-blue-800">
                    <li>"Show me all tax-related entries"</li>
                    <li>"What invoices have amounts over $1000?"</li>
                    <li>"Find GST or VAT references"</li>
                    <li>"Show vendor information"</li>
                  </ul>
                </div>
              </div>
            </div>

            <div className="space-y-4 mb-6 max-h-96 overflow-y-auto">
              {chatHistory.map((msg, idx) => (
                <div key={idx} className={`flex ${msg.type === 'user' ? 'justify-end' : 'justify-start'}`}>
                  {msg.type === 'user' ? (
                    <div className="bg-blue-600 text-white px-4 py-2 rounded-lg max-w-md">
                      {msg.content}
                    </div>
                  ) : (
                    <div className="bg-gray-100 px-4 py-3 rounded-lg max-w-2xl">
                      <div className="text-sm text-gray-600 mb-2">{msg.content.timestamp}</div>
                      <div className="font-medium text-gray-900 mb-2">{msg.content.summary}</div>
                      
                      {msg.content.conceptMatches.length > 0 && (
                        <div className="mt-3">
                          <div className="text-sm font-semibold text-gray-700 mb-2">Concept Matches:</div>
                          {msg.content.conceptMatches.map((match, i) => (
                            <div key={i} className="mb-3 p-2 bg-white rounded border border-gray-200">
                              <div className="font-medium text-blue-600">{match.concept}</div>
                              <div className="text-xs text-gray-600 mb-1">{match.matches} occurrences found</div>
                              {match.data.slice(0, 3).map((d, j) => (
                                <div key={j} className="text-xs text-gray-700 mt-1">
                                  • {d.document}: {d.originalTerm} = {d.value}
                                </div>
                              ))}
                            </div>
                          ))}
                        </div>
                      )}

                      {msg.content.directMatches.length > 0 && (
                        <div className="mt-3">
                          <div className="text-sm font-semibold text-gray-700 mb-2">Direct Matches:</div>
                          <div className="space-y-1">
                            {msg.content.directMatches.slice(0, 5).map((match, i) => (
                              <div key={i} className="text-xs p-2 bg-white rounded border border-gray-200">
                                <span className="font-medium">{match.canonicalConcept}:</span> {match.value}
                                <span className="text-gray-500 ml-2">({match.document})</span>
                              </div>
                            ))}
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              ))}
            </div>

            <div className="flex gap-2">
              <input
                type="text"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                onKeyPress={(e) => e.key === 'Enter' && handleQuery()}
                placeholder="Ask a question about your financial data..."
                className="flex-1 px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
              />
              <button
                onClick={handleQuery}
                disabled={!query.trim()}
                className="px-6 py-3 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition-colors disabled:opacity-50 disabled:cursor-not-allowed flex items-center gap-2"
              >
                <Search className="w-4 h-4" />
                Ask
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
};


export default FinanceConceptTranslator;
