<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ETL Data Flow Tool</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <style>
        body {
            font-family: 'Inter', sans-serif;
            background-color: #f3f4f6;
        }
        .step-item {
            cursor: grab;
            transition: background-color 0.2s;
        }
        .step-item:active {
            cursor: grabbing;
        }
        .dragging {
            opacity: 0.5;
        }
        .canvas-step {
            position: absolute;
            cursor: move;
            user-select: none;
            background-color: white;
            border: 1px solid #e2e8f0;
            border-radius: 0.5rem;
            box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1), 0 2px 4px -2px rgb(0 0 0 / 0.1);
            width: 180px;
            height: 60px;
            display: flex;
            align-items: center;
            padding: 0 1rem;
            transition: border-color 0.2s, box-shadow 0.2s;
        }
        .canvas-step:hover {
            box-shadow: 0 10px 15px -3px rgb(0 0 0 / 0.1), 0 4px 6px -4px rgb(0 0 0 / 0.1);
            border-color: #a5b4fc;
        }
        .canvas-step.selected {
            border-color: #4f46e5;
            box-shadow: 0 0 0 3px rgba(79, 70, 229, 0.4);
        }
        .canvas-step.running .connection-point {
            background-color: #10b981;
        }
        .canvas-step.running {
            animation: pulse 2s infinite;
        }
        @keyframes pulse {
            0%, 100% {
                box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1), 0 2px 4px -2px rgb(0 0 0 / 0.1);
            }
            50% {
                box-shadow: 0 10px 15px -3px rgb(16 185 129 / 0.3), 0 4px 6px -4px rgb(16 185 129 / 0.3);
            }
        }
        .connection-point {
            position: absolute;
            width: 12px;
            height: 12px;
            background-color: #cbd5e1;
            border-radius: 50%;
            border: 2px solid white;
            transition: background-color 0.2s;
            z-index: 10;
        }
        .connection-point:hover {
            background-color: #4f46e5;
            cursor: crosshair;
        }
        .connection-point.top { top: -6px; left: 50%; transform: translateX(-50%); }
        .connection-point.bottom { bottom: -6px; left: 50%; transform: translateX(-50%); }
        .connection-point.left { left: -6px; top: 50%; transform: translateY(-50%); }
        .connection-point.right { right: -6px; top: 50%; transform: translateY(-50%); }
        .delete-step-btn {
            position: absolute;
            top: -8px;
            right: -8px;
            width: 20px;
            height: 20px;
            background-color: #ef4444;
            color: white;
            border-radius: 50%;
            display: none;
            align-items: center;
            justify-content: center;
            cursor: pointer;
            z-index: 11;
            font-size: 12px;
            line-height: 20px;
            text-align: center;
        }
        .canvas-step:hover .delete-step-btn {
            display: flex;
        }

        .canvas-grid {
             background-image: radial-gradient(#d1d5db 1px, transparent 1px);
             background-size: 20px 20px;
        }
        .zoom-wrapper {
            position: absolute;
            width: 100%;
            height: 100%;
            transform-origin: top left;
            transition: transform 0.2s ease-in-out;
        }
        .arrow-layer {
            position: absolute;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            pointer-events: none;
            overflow: visible;
        }
        .hop-delete-handle {
            pointer-events: all;
            cursor: pointer;
            fill: #ef4444;
            opacity: 0;
            transition: opacity 0.2s;
        }
        .hop-delete-handle:hover {
            opacity: 1;
        }
        ::-webkit-scrollbar { width: 8px; }
        ::-webkit-scrollbar-track { background: #f1f1f1; }
        ::-webkit-scrollbar-thumb { background: #d1d5db; border-radius: 4px; }
        ::-webkit-scrollbar-thumb:hover { background: #9ca3af; }
        .menu-item {
             display: block;
             padding: 0.5rem 1rem;
             font-size: 0.875rem;
             color: #374151;
        }
        .menu-item:hover { background-color: #f3f4f6; }
        .tab {
            border-top-left-radius: 0.375rem;
            border-top-right-radius: 0.375rem;
            cursor: pointer;
        }
        .tab.active { background-color: white; border-bottom-color: transparent; }
        .tab:not(.active) { background-color: #f1f5f9; }
        .close-tab-btn { visibility: hidden; }
        .tab:hover .close-tab-btn, .tab.active .close-tab-btn { visibility: visible; }
        .modal-backdrop { background-color: rgba(0,0,0,0.5); z-index: 30; }
        .db-modal-backdrop { background-color: rgba(0,0,0,0.2); z-index: 40; }
        .config-tab { cursor: pointer; border-bottom: 2px solid transparent; }
        .config-tab.active { border-color: #4f46e5; color: #4f46e5; }
        .config-table-input {
            width: 100%;
            border: 1px solid transparent;
            background-color: transparent;
            padding: 2px 4px;
        }
        .config-table-input:focus {
            outline: none;
            border-color: #a5b4fc;
            background-color: white;
        }
        #notification {
            position: fixed;
            bottom: 20px;
            left: 50%;
            transform: translateX(-50%);
            padding: 1rem 2rem;
            border-radius: 0.5rem;
            color: white;
            display: none;
            z-index: 100;
        }
        .notification-success { background-color: #10b981; }
        .notification-error { background-color: #ef4444; }
    </style>
</head>
<body class="flex flex-col h-screen overflow-hidden">

    <!-- Top Navigation Bar -->
    <nav class="bg-slate-700 text-white shadow-md w-full flex-shrink-0">
        <div class="px-4">
            <div class="flex items-center h-12">
                <div class="flex items-center space-x-1 text-sm">
                    <!-- File Menu -->
                    <div class="relative nav-menu">
                        <button class="nav-menu-btn px-3 py-2 rounded-md hover:bg-slate-600">File</button>
                        <div class="nav-menu-content absolute left-0 mt-2 w-48 bg-white rounded-md shadow-lg py-1 z-50 hidden">
                            <a href="#" class="menu-item" id="new-btn">New</a>
                            <a href="#" class="menu-item" id="open-btn">Open</a>
                            <a href="#" class="menu-item" id="save-btn">Save</a>
                            <a href="#" class="menu-item" id="save-as-btn">Save As</a>
                            <a href="#" class="menu-item" id="save-json-btn">Save as JSON</a>
                            <a href="#" class="menu-item">Exit</a>
                        </div>
                    </div>
                     <!-- Edit Menu -->
                    <div class="relative nav-menu">
                        <button class="nav-menu-btn px-3 py-2 rounded-md hover:bg-slate-600">Edit</button>
                        <div class="nav-menu-content absolute left-0 mt-2 w-48 bg-white rounded-md shadow-lg py-1 z-50 hidden">
                            <a href="#" class="menu-item" id="undo-btn">Undo</a>
                            <a href="#" class="menu-item" id="redo-btn">Redo</a>
                            <a href="#" class="menu-item" id="cut-btn">Cut</a>
                            <a href="#" class="menu-item" id="copy-btn">Copy</a>
                            <a href="#" class="menu-item" id="paste-btn">Paste</a>
                            <a href="#" class="menu-item" id="clear-all-btn">Clear All</a>
                        </div>
                    </div>
                     <!-- Action Menu -->
                    <div class="relative nav-menu">
                        <button class="nav-menu-btn px-3 py-2 rounded-md hover:bg-slate-600">Action</button>
                        <div class="nav-menu-content absolute left-0 mt-2 w-48 bg-white rounded-md shadow-lg py-1 z-50 hidden">
                            <a href="#" class="menu-item" id="run-btn">Run</a>
                            <a href="#" class="menu-item" id="stop-btn">Stop</a>
                            <a href="#" class="menu-item" id="zoom-in-btn">Zoom In</a>
                            <a href="#" class="menu-item" id="zoom-out-btn">Zoom Out</a>
                        </div>
                    </div>
                     <!-- Help Menu -->
                    <div class="relative nav-menu">
                        <button class="nav-menu-btn px-3 py-2 rounded-md hover:bg-slate-600">Help</button>
                        <div class="nav-menu-content absolute left-0 mt-2 w-48 bg-white rounded-md shadow-lg py-1 z-50 hidden">
                            <a href="#" class="menu-item">About</a>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </nav>

    <!-- Main Content -->
    <div class="flex flex-grow overflow-hidden">
        <!-- Left Sidebar -->
        <aside id="sidebar" class="w-64 bg-slate-100 border-r border-slate-300 flex-shrink-0 overflow-y-auto p-2">
            <div class="space-y-1">
                <div class="accordion-item">
                    <button class="accordion-header w-full flex justify-between items-center p-2 text-left font-semibold text-slate-700 bg-slate-200 rounded-md hover:bg-slate-300 transition">
                        <span>Input</span>
                        <svg class="w-4 h-4 transition-transform" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 9l-7 7-7-7"></path></svg>
                    </button>
                    <div class="accordion-content pt-1 space-y-1">
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="CSV Input" data-step-category="Input">CSV Input</div>
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="Excel Input" data-step-category="Input">Excel Input</div>
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="Data Grid" data-step-category="Input">Data Grid</div>
                    </div>
                </div>
                 <div class="accordion-item">
                    <button class="accordion-header w-full flex justify-between items-center p-2 text-left font-semibold text-slate-700 bg-slate-200 rounded-md hover:bg-slate-300 transition">
                        <span>Output</span>
                         <svg class="w-4 h-4 transition-transform" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 9l-7 7-7-7"></path></svg>
                    </button>
                    <div class="accordion-content pt-1 space-y-1 hidden">
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="Table Output" data-step-category="Output">Table Output</div>
                    </div>
                </div>
                 <div class="accordion-item">
                    <button class="accordion-header w-full flex justify-between items-center p-2 text-left font-semibold text-slate-700 bg-slate-200 rounded-md hover:bg-slate-300 transition">
                        <span>Transform</span>
                         <svg class="w-4 h-4 transition-transform" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 9l-7 7-7-7"></path></svg>
                    </button>
                    <div class="accordion-content pt-1 space-y-1 hidden">
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="Sort Rows" data-step-category="Transform">Sort Rows</div>
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="Select Values" data-step-category="Transform">Select Values</div>
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="Merge Join" data-step-category="Transform">Merge Join</div>
                        <div draggable="true" class="step-item bg-white p-2 border border-slate-300 rounded-md text-slate-800 text-sm" data-step-type="Calculator" data-step-category="Transform">Calculator</div>
                    </div>
                </div>
            </div>
        </aside>

        <!-- Main Canvas Area -->
        <main class="flex-grow bg-slate-50 flex flex-col">
            <div class="bg-white m-4 rounded-lg shadow-inner h-full flex flex-col">
                <div id="tabs-container" class="flex-shrink-0 border-b border-slate-200 pl-2 pt-2"></div>
                <div id="content-area" class="flex-grow p-4 relative overflow-auto">
                    <div id="welcome-screen" class="w-full h-full flex flex-col items-center justify-center">
                         <h1 class="text-2xl font-bold text-slate-700 mb-2">Welcome to my ETL</h1>
                         <p class="text-slate-500">Special Thanks To Vansh </p>
                    </div>
                </div>
            </div>
        </main>
    </div>

    <!-- Modals -->
    <div id="save-modal" class="fixed inset-0 z-30 hidden items-center justify-center modal-backdrop">
        <div class="bg-white rounded-lg shadow-xl p-6 w-full max-w-md">
            <h3 class="text-lg font-medium leading-6 text-gray-900">Save Transformation</h3>
            <div class="mt-4">
                <label for="transformation-name" class="block text-sm font-medium text-gray-700">Name</label>
                <input type="text" id="transformation-name" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm focus:border-indigo-500 focus:ring-indigo-500 sm:text-sm" placeholder="My Awesome Flow">
            </div>
            <div class="mt-6 flex justify-end space-x-3">
                <button type="button" class="cancel-modal-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                <button type="button" id="confirm-save-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">Save</button>
            </div>
        </div>
    </div>
    <div id="open-modal" class="fixed inset-0 z-30 hidden items-center justify-center modal-backdrop">
         <div class="bg-white rounded-lg shadow-xl p-6 w-full max-w-md">
            <h3 class="text-lg font-medium leading-6 text-gray-900">Open Transformation</h3>
            <div class="mt-4">
                <label for="open-transformation-name" class="block text-sm font-medium text-gray-700">Name</label>
                <input type="text" id="open-transformation-name" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm" placeholder="Enter flow name">
                <p id="open-status" class="text-xs text-red-600 mt-2 h-4"></p>
            </div>
            <div class="mt-6 flex justify-end space-x-3">
                <button type="button" class="cancel-modal-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                <button type="button" id="confirm-open-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">Open</button>
            </div>
        </div>
    </div>
    
    <!-- Generic Config Modal -->
    <div id="config-modal" class="fixed inset-0 modal-backdrop hidden items-center justify-center overflow-y-auto p-4">
        <!-- Configuration content will be injected here -->
    </div>

    <!-- DB Connection Modal (Second Level) -->
    <div id="db-config-modal" class="fixed inset-0 db-modal-backdrop hidden items-center justify-center overflow-y-auto p-4">
        <!-- DB Connection content will be injected here -->
    </div>

    <!-- Notification -->
    <div id="notification"></div>
    
    <!-- CSV Config Template -->
    <template id="csv-config-template">
        <div class="bg-white rounded-lg shadow-xl w-full max-w-4xl my-auto">
            <div class="p-6 border-b">
                 <h3 class="text-xl font-semibold leading-6 text-gray-900">CSV File Settings</h3>
            </div>
            <div class="p-6 space-y-6">
                <div class="grid grid-cols-1 md:grid-cols-2 gap-6">
                    <div>
                        <label class="block text-sm font-medium text-gray-700">Step name</label>
                        <input type="text" id="csv-step-name" value="CSV Input" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                    </div>
                     <div>
                        <label class="block text-sm font-medium text-gray-700">Filename</label>
                        <div class="mt-1 flex rounded-md shadow-sm">
                            <input type="text" id="csv-filename" class="block w-full rounded-none rounded-l-md border-gray-300" readonly>
                            <input type="file" id="csv-file-input" class="hidden" accept=".csv">
                            <button type="button" id="csv-browse-btn" class="relative -ml-px inline-flex items-center space-x-2 rounded-r-md border border-gray-300 bg-gray-50 px-4 py-2 text-sm font-medium text-gray-700 hover:bg-gray-100">Browse</button>
                        </div>
                    </div>
                </div>
                <div class="grid grid-cols-2 md:grid-cols-4 gap-6">
                    <div>
                        <label for="csv-delimiter" class="block text-sm font-medium text-gray-700">Delimiter</label>
                        <input type="text" id="csv-delimiter" value="," class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                    </div>
                     <div>
                        <label for="csv-enclosure" class="block text-sm font-medium text-gray-700">Enclosure</label>
                        <input type="text" id="csv-enclosure" value='"' class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                    </div>
                     <div>
                        <label for="csv-buffer-size" class="block text-sm font-medium text-gray-700">NIO buffer size</label>
                        <input type="text" id="csv-buffer-size" value="50000" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                    </div>
                </div>
                 <div class="grid grid-cols-2 md:grid-cols-4 gap-6 items-end">
                    <div>
                        <label for="csv-encoding" class="block text-sm font-medium text-gray-700">File encoding</label>
                        <select id="csv-encoding" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                            <option>UTF-8</option>
                            <option>UTF-16</option>
                            <option>ISO-8859-1</option>
                        </select>
                    </div>
                    <div>
                        <label for="csv-format" class="block text-sm font-medium text-gray-700">Format</label>
                        <select id="csv-format" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                            <option>mixed</option>
                            <option>unix</option>
                            <option>dos</option>
                        </select>
                    </div>
                    <div class="col-span-2">
                        <div class="flex items-center space-x-4">
                            <div class="flex items-start"><div class="flex h-5 items-center"><input id="csv-lazy-conversion" type="checkbox" class="h-4 w-4 rounded border-gray-300"></div><div class="ml-2 text-sm"><label for="csv-lazy-conversion">Lazy conversion?</label></div></div>
                            <div class="flex items-start"><div class="flex h-5 items-center"><input id="csv-header-present" type="checkbox" checked class="h-4 w-4 rounded border-gray-300"></div><div class="ml-2 text-sm"><label for="csv-header-present">Header row present?</label></div></div>
                        </div>
                    </div>
                </div>
                <div class="border-t border-gray-200 pt-6">
                    <div class="flex justify-between items-center">
                        <h4 class="text-lg font-medium">Fields</h4>
                        <button type="button" id="csv-get-fields-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">Get Fields</button>
                    </div>
                    <div class="mt-4 max-h-60 overflow-y-auto border rounded-lg">
                        <table class="min-w-full divide-y divide-gray-200">
                            <thead class="bg-gray-50"><tr><th class="px-4 py-2 text-left text-xs font-medium uppercase">#</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Name</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Type</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Format</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Length</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Trim type</th></tr></thead>
                            <tbody id="csv-fields-table" class="bg-white divide-y divide-gray-200"></tbody>
                        </table>
                    </div>
                </div>
            </div>
            <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" class="cancel-config-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-csv-config-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>
    
    <!-- Excel Config Template -->
    <template id="excel-config-template">
        <div class="bg-white rounded-lg shadow-xl w-full max-w-5xl my-auto">
            <div class="p-6 border-b flex justify-between items-center">
                 <h3 class="text-xl font-semibold leading-6 text-gray-900">Microsoft Excel Input</h3>
                 <input type="text" id="excel-step-name" value="Excel Input" class="text-sm rounded-md border-gray-300 shadow-sm text-indigo-600 font-semibold focus:border-indigo-500 focus:ring-indigo-500">
            </div>
            <div class="p-6" style="max-height: 70vh; overflow-y: auto;">
                <!-- Config Tabs -->
                <div class="border-b border-gray-200">
                    <nav class="-mb-px flex space-x-6" id="excel-config-tabs">
                        <a href="#" class="config-tab active" data-tab="files">Files</a>
                        <a href="#" class="config-tab" data-tab="sheets">Sheets</a>
                        <a href="#" class="config-tab" data-tab="fields">Fields</a>
                    </nav>
                </div>

                <!-- Tab Content -->
                <div id="excel-config-content" class="mt-6">
                    <!-- Files Tab -->
                    <div class="config-tab-content" data-tab="files">
                        <div class="space-y-4">
                            <div>
                                <label class="block text-sm font-medium text-gray-700">Spread sheet type (engine)</label>
                                <select id="excel-spreadsheet-type" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                                    <option>Excel 97-2003 (XLS)</option>
                                    <option>Excel 2007 (XLSX)</option>
                                </select>
                            </div>
                            <div>
                                <label class="block text-sm font-medium text-gray-700">File or Directory</label>
                                <div class="mt-1 flex items-center space-x-2">
                                    <input type="text" id="excel-file-directory" class="block w-full rounded-md border-gray-300 shadow-sm">
                                    <input type="file" id="excel-file-input" class="hidden" accept=".xls,.xlsx">
                                    <button id="excel-browse-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Browse...</button>
                                    <button id="excel-add-file-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Add</button>
                                </div>
                            </div>
                            <div class="border rounded-lg overflow-hidden max-h-60 overflow-y-auto">
                                <table class="min-w-full divide-y divide-gray-200">
                                    <thead class="bg-gray-50"><tr class="text-left text-xs font-medium uppercase"><th class="p-2">#</th><th class="p-2">File/Directory</th><th class="p-2">Wildcard</th><th class="p-2">Required</th></tr></thead>
                                    <tbody id="excel-selected-files-table" class="bg-white divide-y divide-gray-200 text-sm">
                                        <!-- Files added here -->
                                    </tbody>
                                </table>
                            </div>
                        </div>
                    </div>
                    <!-- Sheets Tab -->
                    <div class="config-tab-content hidden" data-tab="sheets">
                         <h4 class="text-lg font-medium">List of sheets to read</h4>
                         <div class="mt-4 border rounded-lg overflow-hidden max-h-60 overflow-y-auto">
                            <table class="min-w-full divide-y divide-gray-200">
                                <thead class="bg-gray-50"><tr class="text-left text-xs font-medium uppercase"><th class="p-2">#</th><th class="p-2">Sheet name</th><th class="p-2">Start row</th><th class="p-2">Start column</th></tr></thead>
                                <tbody id="excel-sheets-table" class="bg-white divide-y divide-gray-200 text-sm">
                                    <!-- Sheets added here -->
                                </tbody>
                            </table>
                         </div>
                         <div class="mt-4">
                            <button id="excel-get-sheets-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get sheetname(s)...</button>
                         </div>
                    </div>
                     <!-- Fields Tab -->
                    <div class="config-tab-content hidden" data-tab="fields">
                        <h4 class="text-lg font-medium">Fields</h4>
                        <div class="mt-4 border rounded-lg overflow-hidden max-h-60 overflow-y-auto">
                            <table class="min-w-full divide-y divide-gray-200">
                                <thead class="bg-gray-50"><tr><th class="px-4 py-2 text-left text-xs font-medium uppercase">Name</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Type</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Length</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Format</th><th class="px-4 py-2 text-left text-xs font-medium uppercase">Trim type</th></tr></thead>
                                <tbody id="excel-fields-table" class="bg-white divide-y divide-gray-200"></tbody>
                            </table>
                        </div>
                        <div class="mt-4">
                           <button id="excel-get-fields-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get fields from header row...</button>
                        </div>
                    </div>
                </div>
            </div>
            <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" class="cancel-config-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-excel-config-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>

    <!-- Merge Join Config Template -->
    <template id="merge-join-config-template">
         <div class="bg-white rounded-lg shadow-xl w-full max-w-3xl my-auto">
            <div class="p-6 border-b">
                 <h3 class="text-xl font-semibold leading-6 text-gray-900">Merge Join</h3>
            </div>
            <div class="p-6 space-y-6">
                <!-- General Settings -->
                <div class="p-4 border rounded-md">
                    <h4 class="text-lg font-medium mb-4">General Settings</h4>
                    <div class="grid grid-cols-2 gap-6">
                        <div>
                            <label class="block text-sm font-medium text-gray-700">Step name</label>
                            <input type="text" id="merge-step-name" value="Merge Join" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                        </div>
                        <div>
                            <label class="block text-sm font-medium text-gray-700">First Step</label>
                            <select id="merge-first-step" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm"></select>
                        </div>
                        <div>
                            <label class="block text-sm font-medium text-gray-700">Second Step</label>
                            <select id="merge-second-step" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm"></select>
                        </div>
                        <div>
                            <label class="block text-sm font-medium text-gray-700">Join Type</label>
                            <select id="merge-join-type" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                                <option>INNER</option>
                                <option>LEFT OUTER</option>
                                <option>RIGHT OUTER</option>
                                <option>FULL OUTER</option>
                            </select>
                        </div>
                    </div>
                </div>
                <!-- Key Fields -->
                <div class="p-4 border rounded-md">
                    <h4 class="text-lg font-medium mb-4">Key Fields</h4>
                    <div class="grid grid-cols-2 gap-6">
                        <div>
                            <label class="block text-sm font-medium text-gray-700">Keys for 1st step:</label>
                             <div class="mt-2 max-h-40 overflow-y-auto border rounded-lg">
                                <table class="min-w-full divide-y divide-gray-200">
                                    <thead class="bg-gray-50"><tr><th class="p-2 text-left text-xs font-medium uppercase">#</th><th class="p-2 text-left text-xs font-medium uppercase">Key field</th></tr></thead>
                                    <tbody id="merge-keys-1" class="bg-white divide-y divide-gray-200 text-sm"><tr><td class="p-2">1</td><td class="p-2"><select class="w-full config-table-input"></select></td></tr></tbody>
                                </table>
                             </div>
                             <button id="merge-get-keys1-btn" type="button" class="mt-2 rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get key fields</button>
                        </div>
                        <div>
                            <label class="block text-sm font-medium text-gray-700">Keys for 2nd step:</label>
                             <div class="mt-2 max-h-40 overflow-y-auto border rounded-lg">
                                <table class="min-w-full divide-y divide-gray-200">
                                    <thead class="bg-gray-50"><tr><th class="p-2 text-left text-xs font-medium uppercase">#</th><th class="p-2 text-left text-xs font-medium uppercase">Key field</th></tr></thead>
                                    <tbody id="merge-keys-2" class="bg-white divide-y divide-gray-200 text-sm"><tr><td class="p-2">1</td><td class="p-2"><select class="w-full config-table-input"></select></td></tr></tbody>
                                </table>
                             </div>
                             <button id="merge-get-keys2-btn" type="button" class="mt-2 rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get key fields</button>
                        </div>
                    </div>
                </div>
            </div>
            <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" class="cancel-config-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-merge-join-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>
    
    <!-- Sort Rows Config Template -->
    <template id="sort-rows-config-template">
        <div class="bg-white rounded-lg shadow-xl w-full max-w-4xl my-auto">
             <div class="p-6 border-b flex justify-between items-center">
                 <h3 class="text-xl font-semibold leading-6 text-gray-900">Sort rows</h3>
            </div>
            <div class="p-6 space-y-4">
                <div>
                    <label class="block text-sm font-medium text-gray-700">Step name</label>
                    <input type="text" id="sort-step-name" value="Sort rows" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                </div>
                <div class="border-t pt-4">
                    <h4 class="text-lg font-medium">Fields</h4>
                    <div class="mt-2 border rounded-lg overflow-hidden max-h-60 overflow-y-auto">
                         <table class="min-w-full divide-y divide-gray-200">
                            <thead class="bg-gray-50"><tr><th class="p-2 text-left text-xs font-medium uppercase">Fieldname</th><th class="p-2 text-left text-xs font-medium uppercase">Ascending</th><th class="p-2 text-left text-xs font-medium uppercase">Case sensitive</th></tr></thead>
                            <tbody id="sort-fields-table" class="bg-white divide-y divide-gray-200 text-sm">
                                <!-- Fields will be populated here -->
                            </tbody>
                        </table>
                    </div>
                     <div class="mt-4">
                        <button id="sort-get-fields-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get Fields</button>
                     </div>
                </div>
            </div>
            <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" class="cancel-config-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-sort-rows-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>

    <!-- Select Values Config Template -->
     <template id="select-values-config-template">
        <div class="bg-white rounded-lg shadow-xl w-full max-w-5xl my-auto">
            <div class="p-6 border-b flex justify-between items-center">
                 <h3 class="text-xl font-semibold leading-6 text-gray-900">Select values</h3>
            </div>
            <div class="p-6" style="max-height: 70vh; overflow-y: auto;">
                <div>
                    <label class="block text-sm font-medium text-gray-700">Step name</label>
                    <input type="text" id="select-values-step-name" value="Select values" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm mb-4">
                </div>
                 <!-- Config Tabs -->
                <div class="border-b border-gray-200">
                    <nav class="-mb-px flex space-x-6" id="select-values-tabs">
                        <a href="#" class="config-tab active" data-tab="select">Select & Alter</a>
                        <a href="#" class="config-tab" data-tab="remove">Remove</a>
                        <a href="#" class="config-tab" data-tab="meta">Meta-data</a>
                    </nav>
                </div>
                 <!-- Tab Content -->
                <div id="select-values-content" class="mt-6">
                    <!-- Select & Alter Tab -->
                    <div class="config-tab-content" data-tab="select">
                         <div class="flex justify-end mb-2">
                            <button id="select-values-get-fields-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get fields to select</button>
                        </div>
                        <div class="border rounded-lg overflow-hidden max-h-80 overflow-y-auto">
                             <table class="min-w-full divide-y divide-gray-200">
                                <thead class="bg-gray-50"><tr><th class="p-2 text-left text-xs font-medium uppercase">#</th><th class="p-2 text-left text-xs font-medium uppercase">Fieldname</th><th class="p-2 text-left text-xs font-medium uppercase">Rename to</th><th class="p-2 text-left text-xs font-medium uppercase">Length</th><th class="p-2 text-left text-xs font-medium uppercase">Precision</th></tr></thead>
                                <tbody id="select-values-fields-table" class="bg-white divide-y divide-gray-200 text-sm"></tbody>
                            </table>
                        </div>
                    </div>
                     <!-- Remove Tab -->
                    <div class="config-tab-content hidden" data-tab="remove">
                        <div class="flex justify-end mb-2">
                            <button id="select-values-get-fields-remove-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get fields to select</button>
                        </div>
                         <div class="border rounded-lg overflow-hidden max-h-80 overflow-y-auto">
                             <table class="min-w-full divide-y divide-gray-200">
                                <thead class="bg-gray-50"><tr><th class="p-2 w-10 text-center"><input type="checkbox" id="select-values-remove-all-checkbox"></th><th class="p-2 text-left text-xs font-medium uppercase">Fieldname</th></tr></thead>
                                <tbody id="select-values-remove-table" class="bg-white divide-y divide-gray-200 text-sm"></tbody>
                            </table>
                        </div>
                    </div>
                    <!-- Meta-data Tab -->
                    <div class="config-tab-content hidden" data-tab="meta">
                        <div class="flex justify-end mb-2">
                            <button id="select-values-get-fields-meta-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get fields to select</button>
                        </div>
                         <div class="border rounded-lg overflow-hidden max-h-80 overflow-y-auto">
                             <table class="min-w-full divide-y divide-gray-200">
                                <thead class="bg-gray-50"><tr><th class="p-2 text-left text-xs font-medium uppercase">#</th><th class="p-2 text-left text-xs font-medium uppercase">Fieldname</th><th class="p-2 text-left text-xs font-medium uppercase">Rename to</th><th class="p-2 text-left text-xs font-medium uppercase">Type</th><th class="p-2 text-left text-xs font-medium uppercase">Format</th></tr></thead>
                                <tbody id="select-values-meta-table" class="bg-white divide-y divide-gray-200 text-sm"></tbody>
                            </table>
                        </div>
                    </div>
                </div>
            </div>
            <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" class="cancel-config-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-select-values-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>
    
    <!-- Calculator Config Template -->
     <template id="calculator-config-template">
         <div class="bg-white rounded-lg shadow-xl w-full max-w-6xl my-auto">
            <div class="p-6 border-b flex justify-between items-center">
                 <h3 class="text-xl font-semibold leading-6 text-gray-900">Calculator</h3>
            </div>
            <div class="p-6" style="max-height: 70vh; overflow-y: auto;">
                <div>
                    <label class="block text-sm font-medium text-gray-700">Step name</label>
                    <input type="text" id="calculator-step-name" value="Calculator" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm mb-4">
                </div>
                <div class="border-t pt-4">
                    <h4 class="text-lg font-medium">Fields</h4>
                     <div class="mt-2 border rounded-lg overflow-hidden max-h-80 overflow-y-auto">
                        <table class="min-w-full divide-y divide-gray-200">
                            <thead class="bg-gray-50"><tr class="text-left text-xs font-medium uppercase whitespace-nowrap"><th class="p-2">#</th><th class="p-2">New Field</th><th class="p-2">Calculation</th><th class="p-2">Field A</th><th class="p-2">Field B</th><th class="p-2">Field C</th><th class="p-2">Value type</th><th class="p-2">Remove</th></tr></thead>
                            <tbody id="calculator-fields-table" class="bg-white divide-y divide-gray-200 text-sm">
                                <!-- Fields will be populated here -->
                            </tbody>
                        </table>
                    </div>
                    <div class="mt-4">
                        <button id="calculator-add-field-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Add Field</button>
                    </div>
                </div>
            </div>
             <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" class="cancel-config-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-calculator-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>
    
    <!-- Table Output Config Template -->
    <template id="table-output-config-template">
        <div class="bg-white rounded-lg shadow-xl w-full max-w-4xl my-auto">
             <div class="p-6 border-b flex justify-between items-center">
                 <h3 class="text-xl font-semibold leading-6 text-gray-900">Table output</h3>
            </div>
             <div class="p-6 space-y-4" style="max-height: 70vh; overflow-y: auto;">
                <div>
                    <label class="block text-sm font-medium text-gray-700">Step name</label>
                    <input type="text" id="table-output-step-name" value="Table output" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                </div>
                 <div class="grid grid-cols-1 gap-6">
                     <div>
                        <label class="block text-sm font-medium text-gray-700">Connection</label>
                         <div class="mt-1 flex items-center space-x-2">
                             <select id="table-output-connection" class="block w-full rounded-md border-gray-300 shadow-sm"></select>
                             <button id="table-output-new-conn-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50 whitespace-nowrap">New...</button>
                         </div>
                    </div>
                     <div>
                        <label class="block text-sm font-medium text-gray-700">Target table</label>
                        <input type="text" id="table-output-target-table" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                    </div>
                 </div>
                <div class="flex items-center space-x-4">
                    <div class="flex items-start"><div class="flex h-5 items-center"><input id="table-output-truncate" type="checkbox" class="h-4 w-4 rounded border-gray-300"></div><div class="ml-2 text-sm"><label for="table-output-truncate">Truncate table</label></div></div>
                    <div class="flex items-start"><div class="flex h-5 items-center"><input id="table-output-specify-fields" type="checkbox" checked class="h-4 w-4 rounded border-gray-300"></div><div class="ml-2 text-sm"><label for="table-output-specify-fields">Specify database fields</label></div></div>
                </div>

                <div class="border-t pt-4">
                     <h4 class="text-lg font-medium">Database Fields</h4>
                    <p class="text-sm text-gray-500 mb-2">Map your stream fields to the database table fields.</p>
                     <div class="mt-2 border rounded-lg overflow-hidden max-h-60 overflow-y-auto">
                        <table class="min-w-full divide-y divide-gray-200">
                            <thead class="bg-gray-50"><tr><th class="p-2 text-left text-xs font-medium uppercase">Table Field</th><th class="p-2 text-left text-xs font-medium uppercase">Stream Field</th></tr></thead>
                            <tbody id="table-output-fields-table" class="bg-white divide-y divide-gray-200 text-sm"></tbody>
                        </table>
                    </div>
                    <div class="mt-4">
                        <button id="table-output-get-fields-btn" type="button" class="rounded-md bg-white py-2 px-3 text-sm font-semibold text-gray-900 shadow-sm ring-1 ring-inset ring-gray-300 hover:bg-gray-50">Get Fields</button>
                    </div>
                </div>
                
            </div>
             <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" class="cancel-config-btn rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-table-output-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>
    
     <!-- Database Connection Template -->
    <template id="database-connection-template">
        <div class="bg-white rounded-lg shadow-xl w-full max-w-3xl my-auto">
            <div class="p-4 border-b">
                 <h3 class="text-lg font-semibold leading-6 text-gray-900">Database Connection</h3>
            </div>
            <div class="p-6 flex space-x-4">
                <div class="w-1/3 border-r pr-4">
                    <ul>
                        <li class="p-1 rounded-md bg-blue-100 text-blue-700 font-semibold">General</li>
                        <!-- Other options can be added here -->
                    </ul>
                </div>
                <div class="w-2/3 space-y-4">
                    <div>
                        <label class="block text-sm font-medium text-gray-700">Connection name</label>
                        <input type="text" id="db-conn-name" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                    </div>
                     <div class="grid grid-cols-2 gap-4">
                         <div>
                            <label class="block text-sm font-medium text-gray-700">Connection type</label>
                            <select id="db-conn-type" size="8" class="mt-1 block w-full rounded-md border-gray-300 shadow-sm">
                                <option selected>MySQL</option>
                                <option>Oracle</option>
                                <option>PostgreSQL</option>
                                <option>MS SQL Server</option>
                                <option>SQLite</option>
                            </select>
                        </div>
                         <div>
                            <label class="block text-sm font-medium text-gray-700">Settings</label>
                            <div class="mt-1 space-y-2">
                                <input type="text" id="db-host-name" placeholder="Host Name" class="block w-full rounded-md border-gray-300 shadow-sm text-sm" value="localhost">
                                <input type="text" id="db-database-name" placeholder="Database Name" class="block w-full rounded-md border-gray-300 shadow-sm text-sm">
                                <input type="text" id="db-port" placeholder="Port Number" class="block w-full rounded-md border-gray-300 shadow-sm text-sm" value="3306">
                                <input type="text" id="db-username" placeholder="Username" class="block w-full rounded-md border-gray-300 shadow-sm text-sm" value="root">
                                <input type="password" id="db-password" placeholder="Password" class="block w-full rounded-md border-gray-300 shadow-sm text-sm">
                            </div>
                        </div>
                     </div>
                </div>
            </div>
            <div class="p-4 bg-gray-50 flex justify-end space-x-3">
                 <button type="button" id="cancel-db-conn-btn" class="rounded-md border border-gray-300 bg-white py-2 px-4 text-sm font-medium text-gray-700 shadow-sm hover:bg-gray-50">Cancel</button>
                 <button type="button" id="confirm-db-conn-btn" class="rounded-md border border-transparent bg-indigo-600 py-2 px-4 text-sm font-medium text-white shadow-sm hover:bg-indigo-700">OK</button>
            </div>
        </div>
    </template>


    <script>
    document.addEventListener('DOMContentLoaded', () => {
        const accordionHeaders = document.querySelectorAll('.accordion-header');
        accordionHeaders.forEach(header => {
            header.addEventListener('click', () => {
                const content = header.nextElementSibling;
                const icon = header.querySelector('svg');
                const isOpening = content.classList.contains('hidden');
                accordionHeaders.forEach(h => {
                    h.nextElementSibling.classList.add('hidden');
                    h.querySelector('svg').classList.remove('rotate-180');
                });
                if (isOpening) {
                    content.classList.remove('hidden');
                    icon.classList.add('rotate-180');
                }
            });
        });

        const navMenus = document.querySelectorAll('.nav-menu');
        navMenus.forEach(menu => {
            const btn = menu.querySelector('.nav-menu-btn');
            const content = menu.querySelector('.nav-menu-content');
            btn.addEventListener('click', (event) => {
                event.stopPropagation();
                const isHidden = content.classList.contains('hidden');
                navMenus.forEach(otherMenu => otherMenu.querySelector('.nav-menu-content').classList.add('hidden'));
                if (isHidden) content.classList.remove('hidden');
            });
        });
        window.addEventListener('click', () => {
            navMenus.forEach(menu => menu.querySelector('.nav-menu-content').classList.add('hidden'));
        });

        const tabsContainer = document.getElementById('tabs-container');
        const contentArea = document.getElementById('content-area');
        const welcomeScreen = document.getElementById('welcome-screen');
        const steps = document.querySelectorAll('.step-item');
        const saveModal = document.getElementById('save-modal');
        const openModal = document.getElementById('open-modal');
        const configModal = document.getElementById('config-modal');
        const dbConfigModal = document.getElementById('db-config-modal');
        const notification = document.getElementById('notification');
        
        let transformationCount = 0;
        let activeTabId = null;
        let selectedStep = null;
        let clipboard = null;
        let undoBuffer = null;
        let zoomLevels = {};
        let hops = {}; 
        let savedConnections = {};
        let activeStepForConfig = null;
        let fileStore = {}; // Holds File objects for input steps

        function showNotification(message, isError = false) {
            notification.textContent = message;
            notification.className = isError ? 'notification-error' : 'notification-success';
            notification.style.display = 'block';
            setTimeout(() => {
                notification.style.display = 'none';
            }, 3000);
        }

        function getActiveCanvas() { if (!activeTabId) return null; return contentArea.querySelector(`.canvas[data-id='${activeTabId}']`); }
        function getActiveZoomWrapper() { const canvas = getActiveCanvas(); return canvas ? canvas.querySelector('.zoom-wrapper') : null; }
        
          function switchTab(id) {
            activeTabId = id;
            tabsContainer.querySelectorAll('.tab').forEach(tab => tab.classList.toggle('active', tab.dataset.id === id));
            contentArea.querySelectorAll('.canvas').forEach(canvas => canvas.classList.toggle('hidden', canvas.dataset.id !== id));
            deselectAllSteps();
        }

        function closeTab(id) {
            const tabToRemove = tabsContainer.querySelector(`.tab[data-id='${id}']`);
            const canvasToRemove = contentArea.querySelector(`.canvas[data-id='${id}']`);
            tabToRemove?.remove();
            canvasToRemove?.remove();
            delete zoomLevels[id];
            delete hops[id];
            delete fileStore[id];

            if (tabsContainer.children.length === 0) {
                welcomeScreen.classList.remove('hidden');
                activeTabId = null;
            } else if (activeTabId == id) {
                const lastTab = tabsContainer.lastElementChild;
                switchTab(lastTab.dataset.id);
            }
        }

        tabsContainer.addEventListener('click', (e) => {
            const closeButton = e.target.closest('.close-tab-btn');
            const tab = e.target.closest('.tab');
            if (closeButton) {
                closeTab(tab.dataset.id);
            } else if (tab) {
                switchTab(tab.dataset.id);
            }
        });
        
        function createNewTransformation(name = null, data = null) {
            welcomeScreen.classList.add('hidden');
            transformationCount++;
            const newId = `trans-${transformationCount}`;
            const transformationName = name || `Transformation ${transformationCount}`;

            const tab = document.createElement('div');
            tab.className = 'tab inline-flex items-center px-4 py-2 border border-b-0 border-slate-200 text-sm font-medium -mb-px';
            tab.dataset.id = newId;
            tab.innerHTML = `<span>${transformationName}</span><button class="close-tab-btn ml-3 p-0.5 rounded-full hover:bg-slate-200"><svg class="w-3 h-3" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M6 18L18 6M6 6l12 12"></path></svg></button>`;
            tabsContainer.appendChild(tab);

            const canvas = document.createElement('div');
            canvas.className = 'canvas relative w-full h-full canvas-grid rounded-lg';
            canvas.dataset.id = newId;
            canvas.dataset.name = name || "";
            canvas.innerHTML = `<div class="zoom-wrapper"><svg class="arrow-layer"></svg><div class="placeholder absolute inset-0 flex flex-col items-center justify-center pointer-events-none"><div class="text-center p-8 bg-white/80 backdrop-blur-sm rounded-lg shadow-sm"><svg class="mx-auto h-12 w-12 text-slate-400" fill="none" viewBox="0 0 24 24" stroke="currentColor"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="1" d="M9 13h6m-3-3v6m-9 1V7a2 2 0 012-2h6l2 2h6a2 2 0 012 2v8a2 2 0 01-2 2H5a2 2 0 01-2-2z" /></svg><h3 class="mt-2 text-sm font-medium text-slate-900">Empty Transformation</h3><p class="mt-1 text-sm text-slate-500">Get started by dragging a step from the left panel.</p></div></div></div>`;
            contentArea.appendChild(canvas);
            
            zoomLevels[newId] = 1;
            hops[newId] = [];
            if (data) {
                loadTransformationData(canvas, data);
            }
            switchTab(newId);
        }
        
        // Config Modal Logic
        contentArea.addEventListener('dblclick', (e) => {
            const step = e.target.closest('.canvas-step');
            if (!step) return;
            
            if (step.dataset.stepType === 'CSV Input') {
                openCsvConfig(step);
            } else if (step.dataset.stepType === 'Excel Input') {
                openExcelConfig(step);
            } else if (step.dataset.stepType === 'Merge Join') {
                openMergeJoinConfig(step);
            } else if (step.dataset.stepType === 'Sort Rows') {
                openSortRowsConfig(step);
            } else if (step.dataset.stepType === 'Select Values') {
                openSelectValuesConfig(step);
            } else if (step.dataset.stepType === 'Calculator') {
                openCalculatorConfig(step);
            } else if (step.dataset.stepType === 'Table Output') {
                openTableOutputConfig(step);
            }
        });
        
        document.querySelectorAll('.cancel-modal-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                e.target.closest('.modal-backdrop').style.display = 'none';
            });
        });

        // CSV Config
        function openCsvConfig(step) {
            activeStepForConfig = step;
            const template = document.getElementById('csv-config-template');
            const clone = template.content.cloneNode(true);
            configModal.innerHTML = '';
            configModal.appendChild(clone);
            const config = JSON.parse(step.dataset.config || '{}');
            
            configModal.querySelector('#csv-step-name').value = config.stepName || 'CSV Input';
            configModal.querySelector('#csv-filename').value = config.filename || '';
            configModal.querySelector('#csv-delimiter').value = config.delimiter || ',';
            configModal.querySelector('#csv-enclosure').value = config.enclosure || '"';
            configModal.querySelector('#csv-buffer-size').value = config.bufferSize || '50000';
            configModal.querySelector('#csv-encoding').value = config.encoding || 'UTF-8';
            configModal.querySelector('#csv-format').value = config.format || 'mixed';
            configModal.querySelector('#csv-lazy-conversion').checked = config.lazyConversion || false;
            configModal.querySelector('#csv-header-present').checked = config.headerPresent === undefined ? true : config.headerPresent;

            const tableBody = configModal.querySelector('#csv-fields-table');
            tableBody.innerHTML = '';
            if (config.fields) {
                config.fields.forEach((field, index) => {
                    const row = tableBody.insertRow();
                    row.innerHTML = `
                        <td class="px-4 py-2 text-sm text-gray-500">${index + 1}</td>
                        <td class="px-4 py-2 text-sm"><input type="text" value="${field.name}" class="w-full border-none p-0 config-table-input"></td>
                        <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>String</option><option>Integer</option><option>Number</option><option>Date</option></select></td>
                        <td class="px-4 py-2 text-sm"><input type="text" value="${field.format || ''}" class="w-full border-none p-0 config-table-input"></td>
                        <td class="px-4 py-2 text-sm"><input type="text" value="${field.length || '-1'}" class="w-full border-none p-0 config-table-input"></td>
                        <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>none</option><option>left</option><option>right</option><option>both</option></select></td>
                    `;
                    row.cells[2].querySelector('select').value = field.type || 'String';
                    row.cells[5].querySelector('select').value = field.trimType || 'none';
                });
            }

            const csvFileInput = configModal.querySelector('#csv-file-input');
            configModal.querySelector('#csv-browse-btn').addEventListener('click', () => csvFileInput.click());
            csvFileInput.addEventListener('change', (e) => {
                if (e.target.files.length > 0) {
                    const file = e.target.files[0];
                    configModal.querySelector('#csv-filename').value = file.name;
                    fileStore[activeStepForConfig.dataset.id] = file;
                }
            });
            
            configModal.querySelector('#csv-get-fields-btn').addEventListener('click', () => {
                const file = fileStore[activeStepForConfig.dataset.id];
                if (!file) {
                    alert('Please select a file first using the Browse button.');
                    return;
                }
                const reader = new FileReader();
                reader.onload = (e) => {
                    let text = e.target.result;
                    if (text.charCodeAt(0) === 0xFEFF) {
                        text = text.substring(1);
                    }
                    const headerPresent = configModal.querySelector('#csv-header-present').checked;
                    if (!headerPresent) {
                        alert('Cannot get fields if "Header row present?" is not checked.');
                        return;
                    }
                    const firstLine = text.split(/[\r\n]+/)[0].trim();
                    const delimiter = configModal.querySelector('#csv-delimiter').value || ',';
                    const headers = firstLine.split(delimiter);
                    const tableBody = configModal.querySelector('#csv-fields-table');
                    tableBody.innerHTML = '';
                    headers.forEach((header, index) => {
                        const row = tableBody.insertRow();
                        row.innerHTML = `
                            <td class="px-4 py-2 text-sm text-gray-500">${index + 1}</td>
                            <td class="px-4 py-2 text-sm"><input type="text" value="${header.trim()}" class="w-full border-none p-0 config-table-input"></td>
                            <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>String</option><option>Integer</option><option>Number</option><option>Date</option></select></td>
                            <td class="px-4 py-2 text-sm"><input type="text" class="w-full border-none p-0 config-table-input"></td>
                            <td class="px-4 py-2 text-sm"><input type="text" value="-1" class="w-full border-none p-0 config-table-input"></td>
                            <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>none</option><option>left</option><option>right</option><option>both</option></select></td>
                        `;
                    });
                };
                reader.readAsText(file);
            });

            configModal.querySelector('#confirm-csv-config-btn').addEventListener('click', saveCsvConfig);
            configModal.querySelector('.cancel-config-btn').addEventListener('click', () => configModal.style.display = 'none');
            configModal.style.display = 'flex';
        }

        function saveCsvConfig() {
            if (!activeStepForConfig) return;
            const newStepName = configModal.querySelector('#csv-step-name').value;
            activeStepForConfig.querySelector('span').textContent = newStepName;
            
            const config = {
                stepName: newStepName,
                filename: configModal.querySelector('#csv-filename').value,
                delimiter: configModal.querySelector('#csv-delimiter').value,
                enclosure: configModal.querySelector('#csv-enclosure').value,
                bufferSize: configModal.querySelector('#csv-buffer-size').value,
                encoding: configModal.querySelector('#csv-encoding').value,
                format: configModal.querySelector('#csv-format').value,
                lazyConversion: configModal.querySelector('#csv-lazy-conversion').checked,
                headerPresent: configModal.querySelector('#csv-header-present').checked,
                fields: []
            };

            const tableRows = configModal.querySelector('#csv-fields-table').rows;
            for (let row of tableRows) {
                config.fields.push({
                    name: row.cells[1].querySelector('input').value,
                    type: row.cells[2].querySelector('select').value,
                    format: row.cells[3].querySelector('input').value,
                    length: row.cells[4].querySelector('input').value,
                    trimType: row.cells[5].querySelector('select').value,
                });
            }

            activeStepForConfig.dataset.config = JSON.stringify(config);
            configModal.style.display = 'none';
        }
        
        // Excel Config
        function openExcelConfig(step) {
            let selectedExcelFile = null;
            activeStepForConfig = step;
            const template = document.getElementById('excel-config-template');
            configModal.innerHTML = '';
            configModal.appendChild(template.content.cloneNode(true));
            const config = JSON.parse(step.dataset.config || '{}');

            configModal.querySelector('#excel-step-name').value = config.stepName || 'Excel Input';
            configModal.querySelector('#excel-spreadsheet-type').value = config.spreadsheetType || 'Excel 2007 (XLSX)';
            
            const filesTable = configModal.querySelector('#excel-selected-files-table');
            filesTable.innerHTML = '';
            if (config.files) {
                config.files.forEach((file, index) => {
                    const row = filesTable.insertRow();
                    row.innerHTML = `<td class="p-2">${index + 1}</td><td class="p-2">${file.name}</td><td class="p-2">${file.wildcard || ''}</td><td class="p-2">${file.required || 'N'}</td>`;
                });
            }

            const sheetsTable = configModal.querySelector('#excel-sheets-table');
            sheetsTable.innerHTML = '';
            if (config.sheets) {
                 config.sheets.forEach((sheet, index) => {
                    const row = sheetsTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2">${index + 1}</td>
                        <td class="p-2"><input class="config-table-input" type="text" value="${sheet.name}"></td>
                        <td class="p-2"><input class="config-table-input" type="text" value="${sheet.startRow || '0'}"></td>
                        <td class="p-2"><input class="config-table-input" type="text" value="${sheet.startCol || '0'}"></td>
                    `;
                 });
            }
            
            const fieldsTable = configModal.querySelector('#excel-fields-table');
            fieldsTable.innerHTML = '';
            if (config.fields) {
                config.fields.forEach(field => {
                    const row = fieldsTable.insertRow();
                    row.innerHTML = `
                        <td class="px-4 py-2 text-sm"><input type="text" value="${field.name}" class="w-full border-none p-0 config-table-input"></td>
                        <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>String</option><option>Integer</option><option>Number</option><option>Date</option></select></td>
                        <td class="px-4 py-2 text-sm"><input type="text" value="${field.length || '-1'}" class="w-full border-none p-0 config-table-input"></td>
                        <td class="px-4 py-2 text-sm"><input type="text" value="${field.format || ''}" class="w-full border-none p-0 config-table-input"></td>
                        <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>none</option><option>left</option><option>right</option><option>both</option></select></td>
                    `;
                    row.cells[1].querySelector('select').value = field.type || 'String';
                    row.cells[4].querySelector('select').value = field.trimType || 'none';
                });
            }

            // Event Listeners
            const fileInput = configModal.querySelector('#excel-file-input');
            configModal.querySelector('#excel-browse-btn').addEventListener('click', () => fileInput.click());
            fileInput.addEventListener('change', (e) => {
                if(e.target.files.length > 0) {
                    const file = e.target.files[0];
                    selectedExcelFile = file; 
                    fileStore[activeStepForConfig.dataset.id] = file; 
                    configModal.querySelector('#excel-file-directory').value = file.name;
                }
            });
            configModal.querySelector('#excel-add-file-btn').addEventListener('click', () => {
                const filename = configModal.querySelector('#excel-file-directory').value;
                if (!filename) return;
                const newRowIndex = filesTable.rows.length + 1;
                const row = filesTable.insertRow();
                row.innerHTML = `<td class="p-2">${newRowIndex}</td><td class="p-2">${filename}</td><td class="p-2"></td><td class="p-2">Y</td>`;
                configModal.querySelector('#excel-file-directory').value = '';
            });

            configModal.querySelector('#excel-get-sheets-btn').addEventListener('click', () => {
                const file = selectedExcelFile || fileStore[activeStepForConfig.dataset.id];
                if (!file) {
                    alert('Please browse for and add a file first.');
                    return;
                }
                const reader = new FileReader();
                reader.onload = (e) => {
                    const data = e.target.result;
                    const workbook = XLSX.read(data, {type: 'array'});
                    sheetsTable.innerHTML = '';
                    workbook.SheetNames.forEach((name, index) => {
                        const row = sheetsTable.insertRow();
                        row.innerHTML = `
                            <td class="p-2">${index + 1}</td>
                            <td class="p-2"><input class="config-table-input" type="text" value="${name}"></td>
                            <td class="p-2"><input class="config-table-input" type="text" value="0"></td>
                            <td class="p-2"><input class="config-table-input" type="text" value="0"></td>
                        `;
                    });
                };
                reader.readAsArrayBuffer(file);
            });

            configModal.querySelector('#excel-get-fields-btn').addEventListener('click', () => {
                const file = selectedExcelFile || fileStore[activeStepForConfig.dataset.id];
                if (!file) {
                    alert('Please browse for a file first.');
                    return;
                }
                if (sheetsTable.rows.length === 0) {
                    alert('Please get sheet names first.');
                    return;
                }
                const firstSheetName = sheetsTable.rows[0].cells[1].querySelector('input').value;

                const reader = new FileReader();
                reader.onload = (e) => {
                    const data = e.target.result;
                    const workbook = XLSX.read(data, {type: 'array'});
                    const worksheet = workbook.Sheets[firstSheetName];
                    const headers = XLSX.utils.sheet_to_json(worksheet, { header: 1 })[0];
                    
                    fieldsTable.innerHTML = '';
                    headers.forEach(name => {
                        const row = fieldsTable.insertRow();
                        row.innerHTML = `
                            <td class="px-4 py-2 text-sm"><input type="text" value="${name}" class="w-full border-none p-0 config-table-input"></td>
                            <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>String</option><option>Integer</option><option>Number</option><option>Date</option></select></td>
                            <td class="px-4 py-2 text-sm"><input type="text" value="-1" class="w-full border-none p-0 config-table-input"></td>
                            <td class="px-4 py-2 text-sm"><input type="text" class="w-full border-none p-0 config-table-input"></td>
                            <td class="px-4 py-2 text-sm"><select class="w-full border-none p-0 config-table-input"><option>none</option><option>left</option><option>right</option><option>both</option></select></td>
                        `;
                    });
                };
                reader.readAsArrayBuffer(file);
            });

            const tabs = configModal.querySelectorAll('.config-tab');
            const tabContents = configModal.querySelectorAll('.config-tab-content');
            tabs.forEach(tab => {
                tab.addEventListener('click', (e) => {
                    e.preventDefault();
                    tabs.forEach(t => t.classList.remove('active'));
                    tab.classList.add('active');
                    const tabName = tab.dataset.tab;
                    tabContents.forEach(content => {
                        content.classList.toggle('hidden', content.dataset.tab !== tabName);
                    });
                });
            });

            configModal.querySelector('#confirm-excel-config-btn').addEventListener('click', saveExcelConfig);
            configModal.querySelector('.cancel-config-btn').addEventListener('click', () => configModal.style.display = 'none');
            configModal.style.display = 'flex';
        }

        function saveExcelConfig() {
            if (!activeStepForConfig) return;
            const newStepName = configModal.querySelector('#excel-step-name').value;
            activeStepForConfig.querySelector('span').textContent = newStepName;

            const files = [];
            const fileRows = configModal.querySelector('#excel-selected-files-table').rows;
            for(let row of fileRows) {
                files.push({
                    name: row.cells[1].textContent,
                    wildcard: row.cells[2].textContent,
                    required: row.cells[3].textContent,
                });
            }

            const sheets = [];
            const sheetRows = configModal.querySelector('#excel-sheets-table').rows;
            for(let row of sheetRows) {
                sheets.push({
                    name: row.cells[1].querySelector('input').value,
                    startRow: row.cells[2].querySelector('input').value,
                    startCol: row.cells[3].querySelector('input').value,
                });
            }

            const fields = [];
            const fieldRows = configModal.querySelector('#excel-fields-table').rows;
             for (let row of fieldRows) {
                fields.push({
                    name: row.cells[0].querySelector('input').value,
                    type: row.cells[1].querySelector('select').value,
                    length: row.cells[2].querySelector('input').value,
                    format: row.cells[3].querySelector('input').value,
                    trimType: row.cells[4].querySelector('select').value,
                });
            }

            const config = {
                stepName: newStepName,
                spreadsheetType: configModal.querySelector('#excel-spreadsheet-type').value,
                files: files,
                sheets: sheets,
                fields: fields,
            };
            activeStepForConfig.dataset.config = JSON.stringify(config);
            configModal.style.display = 'none';
        }
        
        // Merge Join Config
        function openMergeJoinConfig(step) {
            activeStepForConfig = step;
            const template = document.getElementById('merge-join-config-template');
            configModal.innerHTML = '';
            configModal.appendChild(template.content.cloneNode(true));
            const config = JSON.parse(step.dataset.config || '{}');
            
            configModal.querySelector('#merge-step-name').value = config.stepName || 'Merge Join';
            configModal.querySelector('#merge-join-type').value = config.joinType || 'INNER';

            const firstStepSelect = configModal.querySelector('#merge-first-step');
            const secondStepSelect = configModal.querySelector('#merge-second-step');
            
            const incomingHops = hops[activeTabId].filter(h => h.to === step.dataset.id);
            const sourceStepIds = incomingHops.map(h => h.from);
            
            firstStepSelect.innerHTML = '<option>Select first step...</option>';
            secondStepSelect.innerHTML = '<option>Select second step...</option>';

            getActiveZoomWrapper().querySelectorAll('.canvas-step').forEach(s => {
                if (s !== step) {
                    const stepName = s.querySelector('span').textContent;
                    firstStepSelect.add(new Option(stepName, s.dataset.id));
                    secondStepSelect.add(new Option(stepName, s.dataset.id));
                }
            });

            firstStepSelect.value = sourceStepIds[0] || config.firstStepId || 'Select first step...';
            secondStepSelect.value = sourceStepIds[1] || config.secondStepId || 'Select second step...';
            
            function repopulateKeys(keyData, tableBody, stepId) {
                tableBody.innerHTML = '';
                if (!keyData || keyData.length === 0) {
                    tableBody.innerHTML = `<tr><td class="p-2">1</td><td class="p-2"><select class="w-full config-table-input"></select></td></tr>`;
                    populateKeyFields(stepId, tableBody.querySelector('select'), true);
                    return;
                }
                keyData.forEach((key, index) => {
                    const row = tableBody.insertRow();
                    const select = document.createElement('select');
                    select.className = 'w-full config-table-input';
                    populateKeyFields(stepId, select, true); // silent populate
                    select.value = key;
                    row.innerHTML = `<td class="p-2">${index + 1}</td>`;
                    const cell = row.insertCell();
                    cell.className = 'p-2';
                    cell.appendChild(select);
                });
            }

            repopulateKeys(config.keys1, configModal.querySelector('#merge-keys-1'), firstStepSelect.value);
            repopulateKeys(config.keys2, configModal.querySelector('#merge-keys-2'), secondStepSelect.value);

            // Event Listeners
            configModal.querySelector('#merge-get-keys1-btn').addEventListener('click', () => {
                const stepId = firstStepSelect.value;
                const keySelect = configModal.querySelector('#merge-keys-1 select');
                populateKeyFields(stepId, keySelect);
            });
             configModal.querySelector('#merge-get-keys2-btn').addEventListener('click', () => {
                const stepId = secondStepSelect.value;
                const keySelect = configModal.querySelector('#merge-keys-2 select');
                populateKeyFields(stepId, keySelect);
            });

            configModal.querySelector('#confirm-merge-join-btn').addEventListener('click', saveMergeJoinConfig);
            configModal.querySelector('.cancel-config-btn').addEventListener('click', () => configModal.style.display = 'none');
            configModal.style.display = 'flex';
        }

        function populateKeyFields(stepId, selectElement, silent = false) {
            if (!stepId || stepId.startsWith('Select')) {
                if (!silent) alert('Please select a valid step first.');
                return;
            }
            const sourceStep = document.querySelector(`.canvas-step[data-id="${stepId}"]`);

            if (!sourceStep || !sourceStep.dataset.config) {
                if (!silent) alert('The selected step does not have any fields configured.');
                return;
            }

            const sourceConfig = JSON.parse(sourceStep.dataset.config);
            if (!sourceConfig.fields || sourceConfig.fields.length === 0) {
                if (!silent) alert('No fields found in the selected step.');
                return;
            }
            
            selectElement.innerHTML = '';
            sourceConfig.fields.forEach(field => {
                selectElement.add(new Option(field.name, field.name));
            });
        }
        
        function saveMergeJoinConfig() {
             if (!activeStepForConfig) return;
            const newStepName = configModal.querySelector('#merge-step-name').value;
            activeStepForConfig.querySelector('span').textContent = newStepName;
            
            const keys1 = Array.from(configModal.querySelectorAll('#merge-keys-1 select')).map(sel => sel.value);
            const keys2 = Array.from(configModal.querySelectorAll('#merge-keys-2 select')).map(sel => sel.value);

            const firstStepId = configModal.querySelector('#merge-first-step').value;
            const secondStepId = configModal.querySelector('#merge-second-step').value;

            let outputFields = [];
            const firstStep = getActiveZoomWrapper().querySelector(`[data-id="${firstStepId}"]`);
            const secondStep = getActiveZoomWrapper().querySelector(`[data-id="${secondStepId}"]`);

            if (firstStep && firstStep.dataset.config) {
                const firstConfig = JSON.parse(firstStep.dataset.config);
                if (firstConfig.fields) outputFields = outputFields.concat(firstConfig.fields);
            }
            if (secondStep && secondStep.dataset.config) {
                const secondConfig = JSON.parse(secondStep.dataset.config);
                if (secondConfig.fields) outputFields = outputFields.concat(secondConfig.fields);
            }
            // Remove duplicate fields for simplicity
            outputFields = outputFields.filter((field, index, self) =>
                index === self.findIndex((f) => (f.name === field.name))
            );


            const config = {
                stepName: newStepName,
                firstStepId: firstStepId,
                secondStepId: secondStepId,
                joinType: configModal.querySelector('#merge-join-type').value,
                keys1: keys1,
                keys2: keys2,
                fields: outputFields
            };
            activeStepForConfig.dataset.config = JSON.stringify(config);
            configModal.style.display = 'none';
        }
        
        // Sort Rows Config
        function openSortRowsConfig(step) {
            activeStepForConfig = step;
            const template = document.getElementById('sort-rows-config-template');
            configModal.innerHTML = '';
            configModal.appendChild(template.content.cloneNode(true));
            const config = JSON.parse(step.dataset.config || '{}');

            configModal.querySelector('#sort-step-name').value = config.stepName || 'Sort rows';
            
            const fieldsTable = configModal.querySelector('#sort-fields-table');
            fieldsTable.innerHTML = '';
            if(config.fields) {
                config.fields.forEach(field => {
                    const row = fieldsTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2"><select class="w-full config-table-input"></select></td>
                        <td class="p-2"><select class="w-full config-table-input"><option value="Y">Y</option><option value="N">N</option></select></td>
                        <td class="p-2"><select class="w-full config-table-input"><option value="Y">Y</option><option value="N">N</option></select></td>
                    `;
                    const fieldSelect = row.cells[0].querySelector('select');
                    fieldSelect.dataset.selectedValue = field.name; 
                    row.cells[1].querySelector('select').value = field.ascending;
                    row.cells[2].querySelector('select').value = field.caseSensitive;
                });
            }

            // Event Listeners
            configModal.querySelector('#sort-get-fields-btn').addEventListener('click', () => {
                const incomingHop = hops[activeTabId].find(h => h.to === step.dataset.id);
                if (!incomingHop) {
                    alert('Please connect an input step to the Sort Rows step first.');
                    return;
                }
                const sourceStep = getActiveZoomWrapper().querySelector(`[data-id="${incomingHop.from}"]`);
                 if (!sourceStep || !sourceStep.dataset.config) {
                    alert('The connected input step does not have any fields configured.');
                    return;
                }
                const sourceConfig = JSON.parse(sourceStep.dataset.config);
                if (!sourceConfig.fields || sourceConfig.fields.length === 0) {
                    alert('No fields found in the connected step.');
                    return;
                }
                fieldsTable.innerHTML = '';
                sourceConfig.fields.forEach(field => {
                     const row = fieldsTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2"><select class="w-full config-table-input"></select></td>
                        <td class="p-2"><select class="w-full config-table-input"><option value="Y">Y</option><option value="N">N</option></select></td>
                        <td class="p-2"><select class="w-full config-table-input"><option value="Y">Y</option><option value="N">N</option></select></td>
                    `;
                    const fieldSelect = row.cells[0].querySelector('select');
                    sourceConfig.fields.forEach(f => fieldSelect.add(new Option(f.name, f.name)));
                    fieldSelect.value = field.name;
                });
            });

            configModal.querySelector('#confirm-sort-rows-btn').addEventListener('click', saveSortRowsConfig);
            configModal.querySelector('.cancel-config-btn').addEventListener('click', () => configModal.style.display = 'none');
            
            // Post-render population of selects if needed
            const incomingHop = hops[activeTabId] && hops[activeTabId].find(h => h.to === step.dataset.id);
            if(incomingHop) {
                const sourceStep = getActiveZoomWrapper().querySelector(`[data-id="${incomingHop.from}"]`);
                if(sourceStep && sourceStep.dataset.config) {
                    const sourceConfig = JSON.parse(sourceStep.dataset.config);
                     if (sourceConfig.fields) {
                         fieldsTable.querySelectorAll('select:first-child').forEach(select => {
                             const selectedVal = select.dataset.selectedValue;
                             sourceConfig.fields.forEach(f => select.add(new Option(f.name, f.name)));
                             if(selectedVal) select.value = selectedVal;
                         });
                     }
                }
            }


            configModal.style.display = 'flex';
        }

        function saveSortRowsConfig() {
            if (!activeStepForConfig) return;
            const newStepName = configModal.querySelector('#sort-step-name').value;
            activeStepForConfig.querySelector('span').textContent = newStepName;

            const fields = [];
            const fieldRows = configModal.querySelector('#sort-fields-table').rows;
            for (let row of fieldRows) {
                fields.push({
                    name: row.cells[0].querySelector('select').value,
                    ascending: row.cells[1].querySelector('select').value,
                    caseSensitive: row.cells[2].querySelector('select').value,
                });
            }

            const config = {
                stepName: newStepName,
                fields: fields
            };

            activeStepForConfig.dataset.config = JSON.stringify(config);
            configModal.style.display = 'none';
        }

        // Select Values Config
        function openSelectValuesConfig(step) {
            activeStepForConfig = step;
            const template = document.getElementById('select-values-config-template');
            configModal.innerHTML = '';
            configModal.appendChild(template.content.cloneNode(true));
            const config = JSON.parse(step.dataset.config || '{}');

            configModal.querySelector('#select-values-step-name').value = config.stepName || 'Select values';

            const fieldsTable = configModal.querySelector('#select-values-fields-table');
            const removeTable = configModal.querySelector('#select-values-remove-table');
            const metaTable = configModal.querySelector('#select-values-meta-table');

            fieldsTable.innerHTML = '';
             if (config.selection) {
                config.selection.forEach((field, index) => {
                    const row = fieldsTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2 text-center">${index + 1}</td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.name}" readonly></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.rename || ''}"></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.length || ''}"></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.precision || ''}"></td>
                    `;
                });
            }

            removeTable.innerHTML = '';
             if (config.remove) {
                config.remove.forEach((field, index) => {
                     const row = removeTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2 text-center"><input type="checkbox" class="remove-field-checkbox" data-field-name="${field.name}" ${field.remove ? 'checked' : ''}></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.name}" readonly></td>
                    `;
                });
            }
            
            metaTable.innerHTML = '';
            if (config.meta) {
                 config.meta.forEach((field, index) => {
                     const row = metaTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2 text-center">${index + 1}</td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.name}" readonly></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.rename || ''}"></td>
                        <td class="p-2"><select class="w-full config-table-input"><option>String</option><option>Integer</option><option>Number</option><option>Date</option></select></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.format || ''}"></td>
                    `;
                    row.cells[3].querySelector('select').value = field.type || 'String';
                });
            }

            const getFields = () => {
                const incomingHop = hops[activeTabId] && hops[activeTabId].find(h => h.to === step.dataset.id);
                if (!incomingHop) {
                    alert('Please connect an input step to the Select Values step first.');
                    return null;
                }
                const sourceStep = getActiveZoomWrapper().querySelector(`[data-id="${incomingHop.from}"]`);
                if (!sourceStep || !sourceStep.dataset.config) {
                    alert('The connected input step does not have any fields configured.');
                    return null;
                }
                const sourceConfig = JSON.parse(sourceStep.dataset.config);
                if (!sourceConfig.fields || sourceConfig.fields.length === 0) {
                    alert('No fields found in the connected step.');
                    return null;
                }
                return sourceConfig.fields;
            };
            
            const populateTable = (table, sourceFields, rowBuilder) => {
                table.innerHTML = '';
                sourceFields.forEach(rowBuilder);
            };

            configModal.querySelector('#select-values-get-fields-btn').addEventListener('click', () => {
                const sourceFields = getFields();
                if (!sourceFields) return;
                populateTable(fieldsTable, sourceFields, (field, index) => {
                    const row = fieldsTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2 text-center">${index + 1}</td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.name}" readonly></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" placeholder="Rename here..."></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input"></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input"></td>
                    `;
                });
            });

            configModal.querySelector('#select-values-get-fields-remove-btn').addEventListener('click', () => {
                const sourceFields = getFields();
                if (!sourceFields) return;
                const removedFields = new Set((config.remove || []).filter(f => f.remove).map(f => f.name));
                 populateTable(removeTable, sourceFields, (field, index) => {
                    const isChecked = removedFields.has(field.name);
                    const row = removeTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2 text-center"><input type="checkbox" class="remove-field-checkbox" data-field-name="${field.name}" ${isChecked ? 'checked' : ''}></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.name}" readonly></td>
                    `;
                });
            });
            
             configModal.querySelector('#select-values-get-fields-meta-btn').addEventListener('click', () => {
                const sourceFields = getFields();
                if (!sourceFields) return;
                 populateTable(metaTable, sourceFields, (field, index) => {
                    const row = metaTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2 text-center">${index + 1}</td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" value="${field.name}" readonly></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input" placeholder="Rename here..."></td>
                        <td class="p-2"><select class="w-full config-table-input"><option>String</option><option>Integer</option><option>Number</option><option>Date</option></select></td>
                        <td class="p-2"><input type="text" class="w-full config-table-input"></td>
                    `;
                });
            });
            
            configModal.querySelector('#confirm-select-values-btn').addEventListener('click', saveSelectValuesConfig);
            configModal.querySelector('.cancel-config-btn').addEventListener('click', () => configModal.style.display = 'none');
            
             const tabs = configModal.querySelectorAll('.config-tab');
            const tabContents = configModal.querySelectorAll('.config-tab-content');
            tabs.forEach(tab => {
                tab.addEventListener('click', (e) => {
                    e.preventDefault();
                    tabs.forEach(t => t.classList.remove('active'));
                    tab.classList.add('active');
                    const tabName = tab.dataset.tab;
                    tabContents.forEach(content => {
                        content.classList.toggle('hidden', content.dataset.tab !== tabName);
                    });
                });
            });

            configModal.style.display = 'flex';
        }

        function saveSelectValuesConfig() {
            if (!activeStepForConfig) return;
            const newStepName = configModal.querySelector('#select-values-step-name').value;
            activeStepForConfig.querySelector('span').textContent = newStepName;

            const selection = [];
            configModal.querySelector('#select-values-fields-table').querySelectorAll('tr').forEach(row => {
                selection.push({
                    name: row.cells[1].querySelector('input').value,
                    rename: row.cells[2].querySelector('input').value,
                    length: row.cells[3].querySelector('input').value,
                    precision: row.cells[4].querySelector('input').value,
                });
            });

            const remove = [];
            configModal.querySelector('#select-values-remove-table').querySelectorAll('tr').forEach(row => {
                 const checkbox = row.querySelector('.remove-field-checkbox');
                 if (checkbox) {
                    remove.push({ 
                        name: row.cells[1].querySelector('input').value,
                        remove: checkbox.checked
                    });
                 }
            });

            const meta = [];
             configModal.querySelector('#select-values-meta-table').querySelectorAll('tr').forEach(row => {
                meta.push({
                    name: row.cells[1].querySelector('input').value,
                    rename: row.cells[2].querySelector('input').value,
                    type: row.cells[3].querySelector('select').value,
                    format: row.cells[4].querySelector('input').value,
                });
            });

            let outputFields = [];
            let sourceFields = [];
            const incomingHop = hops[activeTabId] && hops[activeTabId].find(h => h.to === activeStepForConfig.dataset.id);
            if (incomingHop) {
                 const sourceStep = getActiveZoomWrapper().querySelector(`[data-id="${incomingHop.from}"]`);
                 if (sourceStep && sourceStep.dataset.config) {
                 const sourceConfig = JSON.parse(sourceStep.dataset.config);
                 sourceFields = sourceConfig.fields ? [...sourceConfig.fields] : [];
                 }
            }

            if (selection.length > 0 && selection.some(f => f.name)) {
                outputFields = selection.map(f => ({ name: f.rename || f.name }));
            } else {
                outputFields = [...sourceFields];
            }
            
            const fieldsToRemove = new Set(remove.filter(f => f.remove).map(f => f.name));
            outputFields = outputFields.filter(f => !fieldsToRemove.has(f.name));

            outputFields.forEach(field => {
                const metaChange = meta.find(m => m.name === field.name);
                if (metaChange) {
                    field.name = metaChange.rename || field.name;
                    field.type = metaChange.type;
                    field.format = metaChange.format;
                }
            });

            const config = {
                stepName: newStepName,
                selection: selection,
                remove: remove,
                meta: meta,
                fields: outputFields,
            };

            activeStepForConfig.dataset.config = JSON.stringify(config);
            configModal.style.display = 'none';
        }

        // Calculator Config
        function openCalculatorConfig(step) {
            activeStepForConfig = step;
            const template = document.getElementById('calculator-config-template');
            configModal.innerHTML = '';
            configModal.appendChild(template.content.cloneNode(true));
            const config = JSON.parse(step.dataset.config || '{}');

            configModal.querySelector('#calculator-step-name').value = config.stepName || 'Calculator';

            const fieldsTable = configModal.querySelector('#calculator-fields-table');
            fieldsTable.innerHTML = '';

            const incomingHop = hops[activeTabId] && hops[activeTabId].find(h => h.to === step.dataset.id);
            let sourceFields = [];
            if (incomingHop) {
                 const sourceStep = getActiveZoomWrapper().querySelector(`[data-id="${incomingHop.from}"]`);
                 if (sourceStep && sourceStep.dataset.config) {
                    const sourceConfig = JSON.parse(sourceStep.dataset.config);
                    if (sourceConfig.fields) sourceFields = sourceConfig.fields;
                 }
            }

            const addCalcRow = (field = {}) => {
                 const row = fieldsTable.insertRow();
                 row.innerHTML = `
                    <td class="p-2 text-center">${fieldsTable.rows.length}</td>
                    <td class="p-2"><input type="text" class="w-full config-table-input new-field" value="${field.newField || ''}"></td>
                    <td class="p-2"><input type="text" class="w-full config-table-input calculation" value="${field.calculation || ''}"></td>
                    <td class="p-2"><select class="w-full config-table-input fieldA"></select></td>
                    <td class="p-2"><select class="w-full config-table-input fieldB"></select></td>
                    <td class="p-2"><select class="w-full config-table-input fieldC"></select></td>
                    <td class="p-2"><select class="w-full config-table-input value-type"><option>Number</option><option>String</option><option>Integer</option><option>Date</option></select></td>
                    <td class="p-2 text-center"><input type="checkbox" class="remove-flag"></td>
                 `;

                 const fieldASelect = row.querySelector('.fieldA');
                 const fieldBSelect = row.querySelector('.fieldB');
                 const fieldCSelect = row.querySelector('.fieldC');
                 
                 fieldASelect.add(new Option('',''));
                 fieldBSelect.add(new Option('',''));
                 fieldCSelect.add(new Option('',''));

                 sourceFields.forEach(f => {
                    fieldASelect.add(new Option(f.name, f.name));
                    fieldBSelect.add(new Option(f.name, f.name));
                    fieldCSelect.add(new Option(f.name, f.name));
                 });

                 fieldASelect.value = field.fieldA || '';
                 fieldBSelect.value = field.fieldB || '';
                 fieldCSelect.value = field.fieldC || '';
                 row.querySelector('.value-type').value = field.valueType || 'Number';
                 row.querySelector('.remove-flag').checked = field.remove || false;
            };

            if (config.calculations && config.calculations.length > 0) {
                config.calculations.forEach(addCalcRow);
            } else {
                addCalcRow(); // Add one empty row by default
            }

            configModal.querySelector('#calculator-add-field-btn').addEventListener('click', () => addCalcRow());
            configModal.querySelector('#confirm-calculator-btn').addEventListener('click', saveCalculatorConfig);
            configModal.querySelector('.cancel-config-btn').addEventListener('click', () => configModal.style.display = 'none');
            configModal.style.display = 'flex';
        }
        
        function saveCalculatorConfig() {
            if (!activeStepForConfig) return;
            const newStepName = configModal.querySelector('#calculator-step-name').value;
            activeStepForConfig.querySelector('span').textContent = newStepName;

            const calculations = [];
            configModal.querySelector('#calculator-fields-table').querySelectorAll('tr').forEach(row => {
                calculations.push({
                    newField: row.querySelector('.new-field').value,
                    calculation: row.querySelector('.calculation').value,
                    fieldA: row.querySelector('.fieldA').value,
                    fieldB: row.querySelector('.fieldB').value,
                    fieldC: row.querySelector('.fieldC').value,
                    valueType: row.querySelector('.value-type').value,
                    remove: row.querySelector('.remove-flag').checked,
                });
            });

            // Determine output fields
            const incomingHop = hops[activeTabId] && hops[activeTabId].find(h => h.to === activeStepForConfig.dataset.id);
            let outputFields = [];
             if (incomingHop) {
                 const sourceStep = getActiveZoomWrapper().querySelector(`[data-id="${incomingHop.from}"]`);
                 if (sourceStep && sourceStep.dataset.config) {
                    const sourceConfig = JSON.parse(sourceStep.dataset.config);
                    if (sourceConfig.fields) outputFields = [...sourceConfig.fields];
                 }
            }
            
            calculations.forEach(calc => {
                if(calc.newField && !outputFields.find(f => f.name === calc.newField)) {
                    outputFields.push({ name: calc.newField, type: calc.valueType });
                }
            });


            const config = {
                stepName: newStepName,
                calculations: calculations,
                fields: outputFields,
            };

            activeStepForConfig.dataset.config = JSON.stringify(config);
            configModal.style.display = 'none';
        }

        // Table Output Config
        function openTableOutputConfig(step) {
            activeStepForConfig = step;
            const template = document.getElementById('table-output-config-template');
            configModal.innerHTML = '';
            configModal.appendChild(template.content.cloneNode(true));
            const config = JSON.parse(step.dataset.config || '{}');

            configModal.querySelector('#table-output-step-name').value = config.stepName || 'Table output';
            
            const connSelect = configModal.querySelector('#table-output-connection');
            connSelect.innerHTML = '';
            for (const connName in savedConnections) {
                connSelect.add(new Option(connName, connName));
            }
            connSelect.value = config.connection || '';

            configModal.querySelector('#table-output-target-table').value = config.targetTable || '';
            configModal.querySelector('#table-output-truncate').checked = config.truncate || false;
            configModal.querySelector('#table-output-specify-fields').checked = config.specifyFields === undefined ? true : config.specifyFields;

            const fieldsTable = configModal.querySelector('#table-output-fields-table');
            fieldsTable.innerHTML = '';
            if (config.fieldMapping) {
                config.fieldMapping.forEach(map => {
                    const row = fieldsTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2"><input class="w-full config-table-input" type="text" value="${map.tableField}"></td>
                        <td class="p-2"><input class="w-full config-table-input" type="text" value="${map.streamField}" readonly></td>
                    `;
                });
            }

            configModal.querySelector('#table-output-get-fields-btn').addEventListener('click', () => {
                 const incomingHop = hops[activeTabId] && hops[activeTabId].find(h => h.to === step.dataset.id);
                if (!incomingHop) {
                    alert('Please connect an input step first.');
                    return;
                }
                const sourceStep = getActiveZoomWrapper().querySelector(`[data-id="${incomingHop.from}"]`);
                if (!sourceStep || !sourceStep.dataset.config) {
                    alert('The connected step has no fields configured.');
                    return;
                }
                const sourceConfig = JSON.parse(sourceStep.dataset.config);
                if (!sourceConfig.fields || sourceConfig.fields.length === 0) {
                    alert('No fields found in the connected step.');
                    return;
                }
                
                fieldsTable.innerHTML = '';
                sourceConfig.fields.forEach(field => {
                    const row = fieldsTable.insertRow();
                    row.innerHTML = `
                        <td class="p-2"><input class="w-full config-table-input" type="text" value="${field.name}"></td>
                        <td class="p-2"><input class="w-full config-table-input" type="text" value="${field.name}" readonly></td>
                    `;
                });
            });

            configModal.querySelector('#table-output-new-conn-btn').addEventListener('click', openDatabaseConnectionModal);
            configModal.querySelector('#confirm-table-output-btn').addEventListener('click', saveTableOutputConfig);
            configModal.querySelector('.cancel-config-btn').addEventListener('click', () => configModal.style.display = 'none');
            configModal.style.display = 'flex';
        }

        function saveTableOutputConfig() {
            if (!activeStepForConfig) return;
            const newStepName = configModal.querySelector('#table-output-step-name').value;
            activeStepForConfig.querySelector('span').textContent = newStepName;

            const fieldMapping = [];
            configModal.querySelector('#table-output-fields-table').querySelectorAll('tr').forEach(row => {
                fieldMapping.push({
                    tableField: row.cells[0].querySelector('input').value,
                    streamField: row.cells[1].querySelector('input').value,
                });
            });

            const config = {
                stepName: newStepName,
                connection: configModal.querySelector('#table-output-connection').value,
                targetTable: configModal.querySelector('#table-output-target-table').value,
                truncate: configModal.querySelector('#table-output-truncate').checked,
                specifyFields: configModal.querySelector('#table-output-specify-fields').checked,
                fieldMapping: fieldMapping
            };

            activeStepForConfig.dataset.config = JSON.stringify(config);
            configModal.style.display = 'none';
        }

        // DB Connection Modal
        function openDatabaseConnectionModal() {
            const template = document.getElementById('database-connection-template');
            dbConfigModal.innerHTML = '';
            dbConfigModal.appendChild(template.content.cloneNode(true));

            dbConfigModal.querySelector('#confirm-db-conn-btn').addEventListener('click', () => {
                const connName = dbConfigModal.querySelector('#db-conn-name').value;
                if (!connName) {
                    alert('Please enter a connection name.');
                    return;
                }
                savedConnections[connName] = {
                    type: dbConfigModal.querySelector('#db-conn-type').value,
                    host: dbConfigModal.querySelector('#db-host-name').value,
                    database: dbConfigModal.querySelector('#db-database-name').value,
                    port: dbConfigModal.querySelector('#db-port').value,
                    user: dbConfigModal.querySelector('#db-username').value,
                    password: dbConfigModal.querySelector('#db-password').value,
                };
                dbConfigModal.style.display = 'none';
                
                // Refresh connection dropdown in the table output modal
                const connSelect = configModal.querySelector('#table-output-connection');
                if (connSelect) {
                    connSelect.innerHTML = '';
                    for (const name in savedConnections) {
                        connSelect.add(new Option(name, name));
                    }
                    connSelect.value = connName;
                }
            });
            
            dbConfigModal.querySelector('#cancel-db-conn-btn').addEventListener('click', () => dbConfigModal.style.display = 'none');
            dbConfigModal.style.display = 'flex';
        }


        // Save/Open Logic
        document.getElementById('save-btn').addEventListener('click', () => {
             if (!activeTabId) return;
            const activeCanvas = getActiveCanvas();
            const currentName = activeCanvas.dataset.name;
            if (currentName) {
                saveTransformation(currentName);
            } else {
                 document.getElementById('transformation-name').value = '';
                 document.getElementById('transformation-name').placeholder = "My Awesome Flow";
                 saveModal.style.display = 'flex';
            }
        });
        document.getElementById('save-as-btn').addEventListener('click', () => {
             if (!activeTabId) return;
            document.getElementById('transformation-name').value = '';
            document.getElementById('transformation-name').placeholder = "Enter new flow name";
            saveModal.style.display = 'flex';
        });
        
        function saveTransformation(name) {
             if (!name) return;
            const wrapper = getActiveZoomWrapper();
            const stepsOnCanvas = wrapper.querySelectorAll('.canvas-step');
            const stepData = Array.from(stepsOnCanvas).map(step => ({ 
                id: step.dataset.id,
                type: step.dataset.stepType, 
                category: step.dataset.stepCategory, 
                left: step.style.left, 
                top: step.style.top,
                config: step.dataset.config ? JSON.parse(step.dataset.config) : {}
            }));
            const hopData = hops[activeTabId];

            const fullData = { steps: stepData, hops: hopData, connections: savedConnections };

            localStorage.setItem(`etl_flow_${name}`, JSON.stringify(fullData));
            
            const activeTab = tabsContainer.querySelector('.tab.active');
            activeTab.querySelector('span').textContent = name;
            getActiveCanvas().dataset.name = name;

            saveModal.style.display = 'none';
        }
        document.getElementById('confirm-save-btn').addEventListener('click', () => {
            const name = document.getElementById('transformation-name').value.trim();
            saveTransformation(name);
        });

        document.getElementById('open-btn').addEventListener('click', () => {
            document.getElementById('open-transformation-name').value = '';
            document.getElementById('open-status').textContent = '';
            openModal.style.display = 'flex';
        });
         document.getElementById('confirm-open-btn').addEventListener('click', () => {
            const name = document.getElementById('open-transformation-name').value.trim();
            const statusEl = document.getElementById('open-status');
            if (!name) { statusEl.textContent = 'Please enter a name.'; return; }
            const key = `etl_flow_${name}`;
            const dataString = localStorage.getItem(key);
            if (dataString) {
                createNewTransformation(name, JSON.parse(dataString));
                openModal.style.display = 'none';
            } else {
                statusEl.textContent = `Transformation "${name}" not found.`;
            }
        });

        function loadTransformationData(canvas, data) {
            const wrapper = canvas.querySelector('.zoom-wrapper');
            const placeholder = wrapper.querySelector('.placeholder');
            if (placeholder) placeholder.style.display = 'none';
            
            savedConnections = data.connections || {};

            data.steps.forEach(stepData => {
                const newStep = createCanvasStep(stepData.type, stepData.category, 0, 0, wrapper, { left: stepData.left, top: stepData.top }, stepData.id);
                if (stepData.config) {
                    newStep.dataset.config = JSON.stringify(stepData.config);
                    newStep.querySelector('span').textContent = stepData.config.stepName || stepData.type;
                }
            });
            
            hops[activeTabId] = data.hops || [];
            redrawHops();
        }
        
        // Hop (Arrow) Drawing Logic & Deletion
        let isDrawingHop = false;
        let hopStartElement = null;
        let tempHopPath = null;
        
        contentArea.addEventListener('mousedown', (e) => {
            const point = e.target.closest('.connection-point');
            if (point) {
                isDrawingHop = true;
                hopStartElement = point.parentElement;
                
                const svgLayer = getActiveZoomWrapper().querySelector('.arrow-layer');
                tempHopPath = document.createElementNS('http://www.w3.org/2000/svg', 'path');
                tempHopPath.setAttribute('stroke', '#4f46e5');
                tempHopPath.setAttribute('stroke-width', '2');
                tempHopPath.setAttribute('fill', 'none');
                svgLayer.appendChild(tempHopPath);
            }
        });

        contentArea.addEventListener('mousemove', (e) => {
            if (isDrawingHop) {
                const [x1, y1] = getStepCenter(hopStartElement);
                const zoom = zoomLevels[activeTabId] || 1;
                const canvasRect = getActiveCanvas().getBoundingClientRect();
                const x2 = (e.clientX - canvasRect.left) / zoom;
                const y2 = (e.clientY - canvasRect.top) / zoom;
                tempHopPath.setAttribute('d', `M ${x1} ${y1} L ${x2} ${y2}`);
            }
        });

        contentArea.addEventListener('mouseup', (e) => {
            if (isDrawingHop) {
                const endPoint = e.target.closest('.connection-point');
                if (endPoint && endPoint.parentElement !== hopStartElement) {
                    const hopEndElement = endPoint.parentElement;
                    hops[activeTabId].push({
                        from: hopStartElement.dataset.id,
                        to: hopEndElement.dataset.id
                    });
                    redrawHops();
                }
                tempHopPath.remove();
                isDrawingHop = false;
                hopStartElement = null;
                tempHopPath = null;
            }
        });
        
        function getStepCenter(stepElement) {
            const x = stepElement.offsetLeft + stepElement.offsetWidth / 2;
            const y = stepElement.offsetTop + stepElement.offsetHeight / 2;
            return [x, y];
        }

        function redrawHops() {
            const wrapper = getActiveZoomWrapper();
            if (!wrapper) return;
            const svgLayer = wrapper.querySelector('.arrow-layer');
            svgLayer.innerHTML = '<defs><marker id="arrowhead" markerWidth="10" markerHeight="7" refX="0" refY="3.5" orient="auto"><polygon points="0 0, 10 3.5, 0 7" fill="#64748b" /></marker></defs>';

            (hops[activeTabId] || []).forEach(hop => {
                const fromStep = wrapper.querySelector(`[data-id="${hop.from}"]`);
                const toStep = wrapper.querySelector(`[data-id="${hop.to}"]`);

                if (fromStep && toStep) {
                    const [x1, y1] = getStepCenter(fromStep);
                    const [x2, y2] = getStepCenter(toStep);
                    
                    const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
                    path.setAttribute('d', `M ${x1} ${y1} L ${x2} ${y2}`);
                    path.setAttribute('stroke', '#64748b');
                    path.setAttribute('stroke-width', '2');
                    path.setAttribute('fill', 'none');
                    path.setAttribute('marker-end', 'url(#arrowhead)');
                    svgLayer.appendChild(path);
                    
                    // Add delete handle
                    const midX = (x1 + x2) / 2;
                    const midY = (y1 + y2) / 2;
                    const deleteHandle = document.createElementNS('http://www.w3.org/2000/svg', 'g');
                    deleteHandle.setAttribute('class', 'hop-delete-handle');
                    deleteHandle.setAttribute('transform', `translate(${midX-8}, ${midY-8})`);
                    deleteHandle.innerHTML = `<rect width="16" height="16" rx="8" fill="#ef4444"></rect><text x="8" y="8" font-size="12" fill="white" text-anchor="middle" dy=".3em">×</text>`;
                    deleteHandle.dataset.from = hop.from;
                    deleteHandle.dataset.to = hop.to;
                    svgLayer.appendChild(deleteHandle);
                }
            });
        }


        // Drag, Drop, Create Step, Selection, Edit, Action
        let draggedItem = null;
        steps.forEach(step => {
            step.addEventListener('dragstart', (e) => {
                if (!activeTabId) { e.preventDefault(); return; }
                draggedItem = e.target;
                e.dataTransfer.setData('text/plain', e.target.dataset.stepType);
                e.dataTransfer.setData('text/category', e.target.dataset.stepCategory);
                setTimeout(() => e.target.classList.add('dragging'), 0);
            });
            step.addEventListener('dragend', () => draggedItem?.classList.remove('dragging'));
        });
        contentArea.addEventListener('dragover', (e) => e.preventDefault());
        contentArea.addEventListener('drop', (e) => {
            e.preventDefault();
            const wrapper = getActiveZoomWrapper();
            if (!wrapper) return;
            const placeholder = wrapper.querySelector('.placeholder');
            if (placeholder) placeholder.style.display = 'none';
            const stepType = e.dataTransfer.getData('text/plain');
            const stepCategory = e.dataTransfer.getData('text/category');
            createCanvasStep(stepType, stepCategory, e.clientX, e.clientY, wrapper);
        });

        function getStepIcon(category) {
            const icons = {
                Input: '<svg class="w-6 h-6 text-blue-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M11 16l-4-4m0 0l4-4m-4 4h14m-5 4v1a3 3 0 01-3 3H6a3 3 0 01-3-3V7a3 3 0 013-3h7a3 3 0 013 3v1"></path></svg>',
                Output: '<svg class="w-6 h-6 text-green-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17 16l4-4m0 0l-4-4m4 4H3m4 4v1a3 3 0 003 3h6a3 3 0 003-3V7a3 3 0 00-3-3H7a3 3 0 00-3 3v1"></path></svg>',
                Transform: '<svg class="w-6 h-6 text-indigo-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9.663 17h4.673M12 3v1m6.364 1.636l-.707.707M21 12h-1M4 12H3m3.343-5.657l-.707-.707m2.828 9.9a5 5 0 117.072 0l-.548.547A3.374 3.374 0 0014 18.469V19a2 2 0 11-4 0v-.531c0-.895-.356-1.754-.988-2.386l-.548-.547z"></path></svg>'
            };
            return icons[category] || icons['Transform'];
        }

        function createCanvasStep(type, category, clientX, clientY, wrapper, pos = null, id = null) {
            const newStep = document.createElement('div');
            newStep.className = 'canvas-step';
            newStep.dataset.stepType = type;
            newStep.dataset.stepCategory = category;
            newStep.innerHTML = `<div class="delete-step-btn">×</div><div class="connection-point top"></div><div class="connection-point right"></div><div class="connection-point bottom"></div><div class="connection-point left"></div><div class="mr-3">${getStepIcon(category)}</div><span class="font-medium text-slate-800 text-sm">${type}</span>`;
            wrapper.appendChild(newStep);
            
            newStep.dataset.id = id || `step-${Date.now()}-${Math.random()}`;


            if (pos) {
                newStep.style.left = pos.left;
                newStep.style.top = pos.top;
            } else {
                const canvasRect = wrapper.parentElement.getBoundingClientRect();
                const zoom = zoomLevels[activeTabId] || 1;
                let left = (clientX - canvasRect.left) / zoom - (newStep.offsetWidth / 2);
                let top = (clientY - canvasRect.top) / zoom - (newStep.offsetHeight / 2);
                newStep.style.left = `${left}px`;
                newStep.style.top = `${top}px`;
            }
            makeDraggableOnCanvas(newStep, wrapper.parentElement);
            return newStep;
        }

        function makeDraggableOnCanvas(element, canvas) {
            element.addEventListener('mousedown', (e) => {
                if (e.target.closest('.connection-point, .delete-step-btn')) return;
                let isDragging = true;
                const zoom = zoomLevels[activeTabId] || 1;
                let offsetX = e.clientX / zoom - element.offsetLeft;
                let offsetY = e.clientY / zoom - element.offsetTop;
                element.style.zIndex = 1000;
                document.body.style.cursor = 'grabbing';
                const onMouseMove = (e) => {
                    if (!isDragging) return;
                    let newLeft = e.clientX / zoom - offsetX;
                    let newTop = e.clientY / zoom - offsetY;
                    element.style.left = `${newLeft}px`;
                    element.style.top = `${newTop}px`;
                    redrawHops();
                };
                const onMouseUp = () => {
                    isDragging = false;
                    element.style.zIndex = 1;
                    document.body.style.cursor = 'default';
                    document.removeEventListener('mousemove', onMouseMove);
                    document.removeEventListener('mouseup', onMouseUp);
                };
                document.addEventListener('mousemove', onMouseMove);
                document.addEventListener('mouseup', onMouseUp);
            });
        }
        
        function deselectAllSteps() {
            if (selectedStep) {
                selectedStep.classList.remove('selected');
                selectedStep = null;
            }
        }
        contentArea.addEventListener('click', e => {
            const deleteBtn = e.target.closest('.delete-step-btn');
            if (deleteBtn) {
                const stepToDelete = deleteBtn.parentElement;
                const stepId = stepToDelete.dataset.id;
                hops[activeTabId] = hops[activeTabId].filter(h => h.from !== stepId && h.to !== stepId);
                delete fileStore[stepId];
                stepToDelete.remove();
                redrawHops();
                return;
            }
            
            const hopDelete = e.target.closest('.hop-delete-handle');
            if(hopDelete) {
                const {from, to} = hopDelete.dataset;
                hops[activeTabId] = hops[activeTabId].filter(h => h.from !== from || h.to !== to);
                redrawHops();
                return;
            }
        });
        contentArea.addEventListener('mousedown', (e) => {
            const step = e.target.closest('.canvas-step');
            if (step && !e.target.closest('.connection-point, .delete-step-btn')) {
                deselectAllSteps();
                step.classList.add('selected');
                selectedStep = step;
            } else if (!e.target.closest('.nav-menu-content, .modal-backdrop, .connection-point')) {
                 deselectAllSteps();
            }
        });
        
        document.getElementById('cut-btn').addEventListener('click', () => {
            if (!selectedStep) return;
            clipboard = { type: selectedStep.dataset.stepType, category: selectedStep.dataset.stepCategory, config: selectedStep.dataset.config };
            undoBuffer = selectedStep;
            
            const stepId = selectedStep.dataset.id;
            hops[activeTabId] = hops[activeTabId].filter(h => h.from !== stepId && h.to !== stepId);

            selectedStep.remove();
            selectedStep = null;
            redrawHops();
        });
        document.getElementById('copy-btn').addEventListener('click', () => {
            if (!selectedStep) return;
            clipboard = { type: selectedStep.dataset.stepType, category: selectedStep.dataset.stepCategory, config: selectedStep.dataset.config };
        });
        document.getElementById('paste-btn').addEventListener('click', () => {
            if (!clipboard) return;
            const wrapper = getActiveZoomWrapper();
            const canvasRect = wrapper.parentElement.getBoundingClientRect();
            const centerX = canvasRect.left + (wrapper.parentElement.clientWidth / 2);
            const centerY = canvasRect.top + (wrapper.parentElement.clientHeight / 2);
            const newStep = createCanvasStep(clipboard.type, clipboard.category, centerX, centerY, wrapper);
            if(clipboard.config) newStep.dataset.config = clipboard.config;
        });
        document.getElementById('undo-btn').addEventListener('click', () => {
            if (!undoBuffer) return;
            const wrapper = getActiveZoomWrapper();
            wrapper.appendChild(undoBuffer);
            undoBuffer = null;
        });
        document.getElementById('new-btn').addEventListener('click', (e) => { e.preventDefault(); createNewTransformation(); });
        document.getElementById('clear-all-btn').addEventListener('click', (e) => {
            e.preventDefault();
            const wrapper = getActiveZoomWrapper();
            if (wrapper) {
                wrapper.querySelectorAll('.canvas-step').forEach(step => step.remove());
                const placeholder = wrapper.querySelector('.placeholder');
                if (placeholder) placeholder.style.display = 'flex';
                hops[activeTabId] = [];
                fileStore = {};
                redrawHops();
                deselectAllSteps();
            }
        });

        // --- Helper functions for file reading and parsing ---
        function readFileAsText(file) {
            return new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.onload = () => resolve(reader.result);
                reader.onerror = () => reject(reader.error);
                reader.readAsText(file);
            });
        }
        
        function readFileAsArrayBuffer(file) {
            return new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.onload = () => resolve(reader.result);
                reader.onerror = () => reject(reader.error);
                reader.readAsArrayBuffer(file);
            });
        }

        function parseCSV(text, delimiter = ',') {
            if (text.charCodeAt(0) === 0xFEFF) {
                text = text.substring(1);
            }
            const lines = text.trim().replace(/\r/g, '').split('\n');
            if (lines.length === 0) return [];
            const header = lines[0].split(delimiter).map(h => h.trim());
            const rows = [];
            for (let i = 1; i < lines.length; i++) {
                if (lines[i].trim() === '') continue;
                const values = lines[i].split(delimiter).map(v => v.trim());
                if (values.length === header.length) {
                    const row = {};
                    for (let j = 0; j < header.length; j++) {
                        row[header[j]] = values[j];
                    }
                    rows.push(row);
                }
            }
            return rows;
        }

        document.getElementById('run-btn').addEventListener('click', async () => {
            const wrapper = getActiveZoomWrapper();
            if (!wrapper) {
                showNotification("No active transformation to run.", true);
                return;
            }
            wrapper.querySelectorAll('.canvas-step').forEach(s => s.classList.add('running'));

            const stepsOnCanvas = wrapper.querySelectorAll('.canvas-step');
            const stepData = Array.from(stepsOnCanvas).map(step => ({ 
                id: step.dataset.id,
                type: step.dataset.stepType, 
                config: step.dataset.config ? JSON.parse(step.dataset.config) : {}
            }));
            const hopData = hops[activeTabId];
            
            const fileContents = {};
            for (const step of stepData) {
                const file = fileStore[step.id];
                if (step.type === 'CSV Input') {
                    if (file) {
                        try {
                            const text = await readFileAsText(file);
                            const delimiter = (step.config && step.config.delimiter) ? step.config.delimiter : ',';
                            fileContents[step.id] = parseCSV(text, delimiter);
                        } catch (error) {
                            showNotification(`Error reading file for step ${step.config.stepName || step.id}`, true);
                            console.error("File read error:", error);
                            wrapper.querySelectorAll('.canvas-step').forEach(s => s.classList.remove('running'));
                            return;
                        }
                    }
                } else if (step.type === 'Excel Input') {
                    if (file) {
                        try {
                            const data = await readFileAsArrayBuffer(file);
                            const workbook = XLSX.read(data, {type: 'array'});
                            const firstSheetName = workbook.SheetNames[0];
                            const worksheet = workbook.Sheets[firstSheetName];
                            fileContents[step.id] = XLSX.utils.sheet_to_json(worksheet);
                        } catch (error) {
                            showNotification(`Error reading Excel file for step ${step.config.stepName || step.id}`, true);
                            console.error("Excel file read error:", error);
                            wrapper.querySelectorAll('.canvas-step').forEach(s => s.classList.remove('running'));
                            return;
                        }
                    }
                }
            }

            const fullData = { steps: stepData, hops: hopData, connections: savedConnections, fileContents: fileContents };
            
            try {
                const response = await fetch('/ETL-Project/run', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(fullData)
                });
                const result = await response.json();
                if (response.ok) {
                    showNotification(result.message);
                } else {
                    showNotification(result.message, true);
                }
            } catch (error) {
                showNotification("Error communicating with backend server.", true);
                console.error("Fetch error:", error);
            } finally {
                 wrapper.querySelectorAll('.canvas-step').forEach(s => s.classList.remove('running'));
            }
        });

        document.getElementById('stop-btn').addEventListener('click', () => {
            const wrapper = getActiveZoomWrapper();
            if (wrapper) wrapper.querySelectorAll('.canvas-step').forEach(s => s.classList.remove('running'));
        });
        document.getElementById('zoom-in-btn').addEventListener('click', () => {
            if (!activeTabId) return;
            zoomLevels[activeTabId] = Math.min(2, (zoomLevels[activeTabId] || 1) + 0.1);
            getActiveZoomWrapper().style.transform = `scale(${zoomLevels[activeTabId]})`;
            redrawHops();
        });
        document.getElementById('zoom-out-btn').addEventListener('click', () => {
            if (!activeTabId) return;
            zoomLevels[activeTabId] = Math.max(0.5, (zoomLevels[activeTabId] || 1) - 0.1);
            getActiveZoomWrapper().style.transform = `scale(${zoomLevels[activeTabId]})`;
            redrawHops();
        });

    });
    </script>
</body>
</html>

