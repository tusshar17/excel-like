import React, { useState, useCallback } from 'react';
import { Upload, Download, AlertCircle, Check, X } from 'lucide-react';

const API_BASE = 'http://localhost:8000';

export default function App() {
  const [file, setFile] = useState(null);
  const [data, setData] = useState(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [selectedCells, setSelectedCells] = useState([]);
  const [isSelecting, setIsSelecting] = useState(false);
  const [startCell, setStartCell] = useState(null);
  const [showModal, setShowModal] = useState(false);
  const [issueType, setIssueType] = useState('merge');

  const handleFileChange = (e) => {
    const selectedFile = e.target.files[0];
    if (selectedFile && selectedFile.name.endsWith('.json')) {
      setFile(selectedFile);
      setError('');
    } else {
      setError('Please select a valid JSON file');
    }
  };

  const handleUpload = async () => {
    if (!file) return;

    setLoading(true);
    setError('');

    const formData = new FormData();
    formData.append('file', file);

    try {
      const response = await fetch(`${API_BASE}/upload`, {
        method: 'POST',
        body: formData,
      });

      if (!response.ok) throw new Error('Upload failed');

      const result = await response.json();
      setData(result.data);
    } catch (err) {
      setError('Failed to upload and process file: ' + err.message);
    } finally {
      setLoading(false);
    }
  };

  const handleMouseDown = (rowIdx, colIdx) => {
    setIsSelecting(true);
    setStartCell({ row: rowIdx, col: colIdx });
    setSelectedCells([{ row: rowIdx, col: colIdx }]);
  };

  const handleMouseEnter = (rowIdx, colIdx) => {
    if (!isSelecting || !startCell) return;

    const minRow = Math.min(startCell.row, rowIdx);
    const maxRow = Math.max(startCell.row, rowIdx);
    const minCol = Math.min(startCell.col, colIdx);
    const maxCol = Math.max(startCell.col, colIdx);

    const cells = [];
    for (let r = minRow; r <= maxRow; r++) {
      for (let c = minCol; c <= maxCol; c++) {
        cells.push({ row: r, col: c });
      }
    }
    setSelectedCells(cells);
  };

  const handleMouseUp = () => {
    setIsSelecting(false);
  };

  const isCellSelected = (rowIdx, colIdx) => {
    return selectedCells.some(cell => cell.row === rowIdx && cell.col === colIdx);
  };

  const handleReportIssue = () => {
    if (selectedCells.length === 0) {
      setError('Please select cells first');
      return;
    }
    setShowModal(true);
  };

  const handleSubmitIssue = async () => {
    setLoading(true);
    setError('');

    try {
      const response = await fetch(`${API_BASE}/restructure`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          data: data,
          selected_cells: selectedCells,
          issue_type: issueType,
        }),
      });

      if (!response.ok) throw new Error('Restructure failed');

      const result = await response.json();
      setData(result.data);
      setSelectedCells([]);
      setShowModal(false);
    } catch (err) {
      setError('Failed to restructure data: ' + err.message);
    } finally {
      setLoading(false);
    }
  };

  const handleDownload = async () => {
    if (!data) return;

    try {
      const response = await fetch(`${API_BASE}/download`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ data }),
      });

      if (!response.ok) throw new Error('Download failed');

      const blob = await response.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'restructured_data.xlsx';
      a.click();
      window.URL.revokeObjectURL(url);
    } catch (err) {
      setError('Failed to download file: ' + err.message);
    }
  };

  return (
    <div className="min-h-screen w-screen bg-gradient-to-br from-blue-50 to-indigo-100 p-6">
      <div className="max-w-7xl mx-auto">
        <div className="bg-white rounded-lg shadow-lg p-6 mb-6">
          <h1 className="text-3xl font-bold text-gray-800 mb-2">AWS Textract Excel Editor</h1>
          <p className="text-gray-600 mb-6">Upload AWS Textract JSON to create and edit Excel data</p>

          {/* Upload Section */}
          <div className="flex flex-wrap gap-4 items-end mb-6">
            <div className="flex-1 min-w-64">
              <label className="block text-sm font-medium text-gray-700 mb-2">
                Upload Textract JSON
              </label>
              <input
                type="file"
                accept=".json"
                onChange={handleFileChange}
                className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-lg file:border-0 file:text-sm file:font-semibold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100"
              />
            </div>
            <button
              onClick={handleUpload}
              disabled={!file || loading}
              className="px-6 py-2 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 disabled:bg-gray-400 disabled:cursor-not-allowed flex items-center gap-2"
            >
              <Upload size={18} />
              Upload & Process
            </button>
          </div>

          {error && (
            <div className="mb-4 p-4 bg-red-50 border border-red-200 rounded-lg flex items-start gap-2">
              <AlertCircle className="text-red-600 mt-0.5" size={20} />
              <span className="text-red-700">{error}</span>
            </div>
          )}

          {/* Action Buttons */}
          {data && (
            <div className="flex gap-4 mb-4">
              <button
                onClick={handleReportIssue}
                disabled={selectedCells.length === 0}
                className="px-4 py-2 bg-orange-600 text-white rounded-lg hover:bg-orange-700 disabled:bg-gray-400 disabled:cursor-not-allowed"
              >
                Report Issue
              </button>
              <button
                onClick={handleDownload}
                className="px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 flex items-center gap-2"
              >
                <Download size={18} />
                Download Excel
              </button>
            </div>
          )}
        </div>

        {/* Table Display */}
        {loading && (
          <div className="flex justify-center items-center py-12">
            <div className="animate-spin rounded-full h-12 w-12 border-b-2 border-indigo-600"></div>
          </div>
        )}

        {data && !loading && (
          <div className="bg-white rounded-lg shadow-lg p-6 overflow-auto">
            <h2 className="text-xl font-semibold text-gray-800 mb-4">Data Table</h2>
            <p className="text-sm text-gray-600 mb-4">
              Click and drag to select cells, then report merge/split issues
            </p>
            <div className="overflow-x-auto">
              <table 
                className="border-collapse border border-gray-300"
                onMouseUp={handleMouseUp}
                onMouseLeave={handleMouseUp}
              >
                <tbody>
                  {data.map((row, rowIdx) => (
                    <tr key={rowIdx}>
                      {row.map((cell, colIdx) => (
                        <td
                          key={colIdx}
                          onMouseDown={() => handleMouseDown(rowIdx, colIdx)}
                          onMouseEnter={() => handleMouseEnter(rowIdx, colIdx)}
                          className={`border border-gray-300 px-4 py-2 min-w-32 cursor-cell select-none ${
                            isCellSelected(rowIdx, colIdx)
                              ? 'bg-indigo-200 border-indigo-500'
                              : 'hover:bg-gray-50'
                          }`}
                        >
                          {cell}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Modal */}
        {showModal && (
          <div className="fixed inset-0 bg-black bg-opacity-50 flex items-center justify-center z-50">
            <div className="bg-white rounded-lg p-6 max-w-md w-full mx-4">
              <h3 className="text-xl font-bold text-gray-800 mb-4">Report Issue</h3>
              <p className="text-gray-600 mb-4">
                Selected {selectedCells.length} cell(s). What issue would you like to report?
              </p>
              
              <div className="space-y-3 mb-6">
                <label className="flex items-center gap-3 cursor-pointer">
                  <input
                    type="radio"
                    value="merge"
                    checked={issueType === 'merge'}
                    onChange={(e) => setIssueType(e.target.value)}
                    className="w-4 h-4"
                  />
                  <div>
                    <div className="font-medium">Merged Cells</div>
                    <div className="text-sm text-gray-600">Split merged cells by adding rows/columns</div>
                  </div>
                </label>
                
                <label className="flex items-center gap-3 cursor-pointer">
                  <input
                    type="radio"
                    value="split"
                    checked={issueType === 'split'}
                    onChange={(e) => setIssueType(e.target.value)}
                    className="w-4 h-4"
                  />
                  <div>
                    <div className="font-medium">Split Cells</div>
                    <div className="text-sm text-gray-600">Merge split cells into one</div>
                  </div>
                </label>
              </div>

              <div className="flex gap-3">
                <button
                  onClick={handleSubmitIssue}
                  disabled={loading}
                  className="flex-1 px-4 py-2 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 disabled:bg-gray-400 flex items-center justify-center gap-2"
                >
                  <Check size={18} />
                  Apply Fix
                </button>
                <button
                  onClick={() => setShowModal(false)}
                  disabled={loading}
                  className="flex-1 px-4 py-2 bg-gray-200 text-gray-700 rounded-lg hover:bg-gray-300 disabled:bg-gray-400 flex items-center justify-center gap-2"
                >
                  <X size={18} />
                  Cancel
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}