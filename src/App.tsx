import React, { useState, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import html2canvas from 'html2canvas';
import { 
  ZoomIn,
  ZoomOut,
  Maximize,
  Plus, 
  X, 
  GripVertical, 
  RotateCcw, 
  Printer, 
  ChevronDown,
  User,
  Zap,
  Upload,
  Loader2
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { cn } from './lib/utils';
import { 
  Task, 
  Function as FunctionType, 
  FunctionInstance,
  EnergyScore, 
  ENERGY_COLORS, 
  INITIAL_FUNCTIONS, 
  INITIAL_TASKS 
} from './constants';

export default function App() {
  const [currentStep, setCurrentStep] = useState<1 | 2>(1);
  const [functions, setFunctions] = useState<FunctionType[]>([]);
  const [instances, setInstances] = useState<FunctionInstance[]>([]);
  const [tasks, setTasks] = useState<Task[]>([]);
  const [zoom, setZoom] = useState(1);
  const [draggedTaskId, setDraggedTaskId] = useState<string | null>(null);
  const [draggedFunctionId, setDraggedFunctionId] = useState<string | null>(null); // Definition ID from sidebar
  const [draggedInstanceId, setDraggedInstanceId] = useState<string | null>(null); // Instance ID from board
  const [activeModalInstanceId, setActiveModalInstanceId] = useState<string | null>(null);
  const [dragOffsets, setDragOffsets] = useState<{ x: number, y: number }>({ x: 0, y: 0 });
  const [dragPreview, setDragPreview] = useState<{ x: number, y: number } | null>(null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editingField, setEditingField] = useState<'name' | 'owner' | null>(null);
  const [isPreparingPrint, setIsPreparingPrint] = useState(false);
  const [printImageUrl, setPrintImageUrl] = useState<string | null>(null);
  const boardRef = useRef<HTMLDivElement>(null);
  const innerBoardRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Initialize data
  useEffect(() => {
    const savedFunctions = localStorage.getItem('organogram_functions');
    const savedInstances = localStorage.getItem('organogram_instances');
    const savedTasks = localStorage.getItem('organogram_tasks');
    const savedStep = localStorage.getItem('organogram_step');

    if (savedFunctions && savedTasks) {
      let parsedFunctions: FunctionType[] = JSON.parse(savedFunctions);
      
      // Migrate old function names to new ones
      const nameMap: Record<string, string> = {
        "Hoofd HR": "HR",
        "Hoofd Beleid": "Beleid",
        "Juridische Zaken": "Juridische zaken",
        "Hoofd Opleidingen": "opleidingen",
        "Administratie": "administratie",
        "Uitvoerende Teams": "uitvoerende teams",
        "Hoofd Facilities": "Facilities",
        "Operational Management": "Operantioneel Management"
      };
      
      parsedFunctions = parsedFunctions.map(f => ({
        ...f,
        name: nameMap[f.name] || f.name
      }));
      
      // Ensure the duplicate "Uitvoerende teams" is present if it was in the requested list
      if (!parsedFunctions.some(f => f.name === "Uitvoerende teams")) {
        parsedFunctions.push({
          id: `func-uitvoerende-teams-2-${Date.now()}`,
          name: "Uitvoerende teams"
        });
      }

      setFunctions(parsedFunctions);
      if (savedInstances) setInstances(JSON.parse(savedInstances));
      
      const parsedTasks: Task[] = JSON.parse(savedTasks);
      setTasks(parsedTasks);
      
      if (savedStep) setCurrentStep(parseInt(savedStep) as 1 | 2);
    } else {
      resetData();
    }
  }, []);

  // Save data
  useEffect(() => {
    if (functions.length > 0) {
      localStorage.setItem('organogram_functions', JSON.stringify(functions));
      localStorage.setItem('organogram_instances', JSON.stringify(instances));
      localStorage.setItem('organogram_tasks', JSON.stringify(tasks));
      localStorage.setItem('organogram_step', currentStep.toString());
    }
  }, [functions, instances, tasks, currentStep]);

  const resetData = () => {
    const initialFunctions: FunctionType[] = INITIAL_FUNCTIONS.map((name, index) => ({
      id: `func-${index}`,
      name
    }));

    setFunctions(initialFunctions);
    setInstances([]);
    setTasks([]);
    setCurrentStep(1);
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const bstr = evt.target?.result;
      const wb = XLSX.read(bstr, { type: 'binary' });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws);

      const newTasks: Task[] = data.map((row: any, index) => {
        const energyRaw = String(row['Energie'] || '?').trim();
        const validEnergies = ['++', '+', '+/-', '-', '--', '?'];
        const energy = validEnergies.includes(energyRaw) ? energyRaw : '?';

        return {
          id: `task-imported-${Date.now()}-${index}`,
          name: row['Taak'] || 'Onbekende taak',
          owner: row['Eigenaar'] || 'Onbekend',
          energy: energy as EnergyScore,
          functionId: null
        };
      });

      setTasks(newTasks);
      if (fileInputRef.current) {
        fileInputRef.current.value = '';
      }
    };
    reader.readAsBinaryString(file);
  };

  const handlePrint = async () => {
    if (!innerBoardRef.current || instances.length === 0) {
      window.print();
      return;
    }

    setIsPreparingPrint(true);

    try {
      const originalZoom = zoom;
      setZoom(1);

      // Give React time to render zoom=1
      await new Promise(resolve => setTimeout(resolve, 300));

      const minX = Math.max(0, Math.min(...instances.map(i => i.x)) - 40);
      const minY = Math.max(0, Math.min(...instances.map(i => i.y)) - 40);
      const maxX = Math.max(...instances.map(i => i.x)) + 250; // 192px width + padding
      const maxY = Math.max(...instances.map(i => i.y)) + 150;
      const width = maxX - minX;
      const height = maxY - minY;

      const canvas = await html2canvas(innerBoardRef.current, {
        x: minX,
        y: minY,
        width: width,
        height: height,
        scale: 2,
        useCORS: true,
        backgroundColor: '#ffffff',
        logging: false
      });

      setPrintImageUrl(canvas.toDataURL('image/png'));
      setZoom(originalZoom);

      setTimeout(() => {
        setIsPreparingPrint(false);
        window.print();
      }, 500);

    } catch (error) {
      console.error("Error generating print image:", error);
      setIsPreparingPrint(false);
      window.print(); // Fallback
    }
  };

  const addFunction = () => {
    const id = `func-${Date.now()}`;
    const newFunc: FunctionType = {
      id,
      name: 'Nieuwe Functie'
    };
    setFunctions([...functions, newFunc]);
    setEditingId(id);
  };

  const addTask = () => {
    const id = `task-${Date.now()}`;
    const newTask: Task = {
      id,
      name: 'Nieuwe Taak',
      owner: 'Onbekend',
      energy: '?',
      functionId: null
    };
    setTasks([...tasks, newTask]);
    setEditingId(id);
    setEditingField('name');
  };

  const removeFunction = (id: string) => {
    setFunctions(functions.filter(f => f.id !== id));
    // Also remove all instances of this function
    const instancesToRemove = instances.filter(inst => inst.functionId === id).map(inst => inst.id);
    setInstances(instances.filter(inst => inst.functionId !== id));
    // Unassign tasks from those instances
    setTasks(tasks.map(t => t.functionId && instancesToRemove.includes(t.functionId) ? { ...t, functionId: null } : t));
  };

  const removeFromBoard = (instanceId: string) => {
    setInstances(instances.filter(inst => inst.id !== instanceId));
    // Unassign tasks from this instance
    setTasks(tasks.map(t => t.functionId === instanceId ? { ...t, functionId: null } : t));
    // Update children instances that reported to this instance
    setInstances(prev => prev.map(inst => inst.parentId === instanceId ? { ...inst, parentId: null } : inst));
  };

  const removeTask = (id: string) => {
    setTasks(tasks.filter(t => t.id !== id));
  };

  const unassignTask = (id: string) => {
    setTasks(tasks.map(t => t.id === id ? { ...t, functionId: null } : t));
  };

  const updateTaskEnergy = (id: string, energy: EnergyScore) => {
    setTasks(tasks.map(t => t.id === id ? { ...t, energy } : t));
  };

  const updateFunctionName = (id: string, name: string) => {
    setFunctions(functions.map(f => f.id === id ? { ...f, name } : f));
    setEditingId(null);
  };

  const updateTaskName = (id: string, name: string) => {
    setTasks(tasks.map(t => t.id === id ? { ...t, name } : t));
    setEditingId(null);
  };

  const updateTaskOwner = (id: string, owner: string) => {
    setTasks(tasks.map(t => t.id === id ? { ...t, owner } : t));
    setEditingId(null);
  };

  const updateInstanceParent = (instanceId: string, parentId: string | null) => {
    setInstances(instances.map(inst => inst.id === instanceId ? { ...inst, parentId } : inst));
  };

  // Drag and Drop Logic
  const onDragStartTask = (e: React.DragEvent, id: string) => {
    setDraggedTaskId(id);
    e.dataTransfer.setData('taskId', id);
    e.dataTransfer.effectAllowed = 'move';
  };

  const reorderFunctions = (startIndex: number, endIndex: number) => {
    const result = Array.from(functions);
    const [removed] = result.splice(startIndex, 1);
    result.splice(endIndex, 0, removed);
    setFunctions(result);
  };

  const onDragStartFunction = (e: React.DragEvent, id: string, isInstance: boolean = false) => {
    if (isInstance) {
      setDraggedInstanceId(id);
      e.dataTransfer.setData('instanceId', id);
    } else {
      setDraggedFunctionId(id);
      e.dataTransfer.setData('functionId', id);
    }
    
    // Calculate offset for smooth positioning on board
    const rect = (e.currentTarget as HTMLElement).getBoundingClientRect();
    const ox = e.clientX - rect.left;
    const oy = e.clientY - rect.top;
    setDragOffsets({ x: ox, y: oy });
    
    e.dataTransfer.setData('offsetX', ox.toString());
    e.dataTransfer.setData('offsetY', oy.toString());
    e.dataTransfer.effectAllowed = 'move';
  };

  const onDragEndFunction = () => {
    setDraggedFunctionId(null);
    setDraggedInstanceId(null);
    setDragPreview(null);
  };

  const onDropSidebar = (e: React.DragEvent, targetIndex: number) => {
    e.preventDefault();
    const sourceId = e.dataTransfer.getData('functionId');
    if (!sourceId) return;

    const sourceIndex = functions.findIndex(f => f.id === sourceId);
    if (sourceIndex !== -1 && sourceIndex !== targetIndex) {
      reorderFunctions(sourceIndex, targetIndex);
    }
  };

  const getSnappedPosition = (x: number, y: number, excludeInstanceId: string | null) => {
    const GRID_SIZE = 40;
    const SNAP_THRESHOLD = 30;
    
    let finalX = Math.round(x / GRID_SIZE) * GRID_SIZE;
    let finalY = Math.round(y / GRID_SIZE) * GRID_SIZE;

    // Global alignment snapping
    const otherInstances = instances.filter(inst => inst.id !== excludeInstanceId);
    
    for (const inst of otherInstances) {
      // Snap to other card's Y if close
      if (Math.abs(y - inst.y) < SNAP_THRESHOLD) {
        finalY = inst.y;
        break;
      }
    }

    for (const inst of otherInstances) {
      // Snap to other card's X if close
      if (Math.abs(x - inst.x) < SNAP_THRESHOLD) {
        finalX = inst.x;
        break;
      }
    }

    return { x: finalX, y: finalY };
  };

  const onDropOnBoard = (e: React.DragEvent) => {
    e.preventDefault();
    const funcId = e.dataTransfer.getData('functionId');
    const instanceId = e.dataTransfer.getData('instanceId');
    const taskId = e.dataTransfer.getData('taskId');

    if (boardRef.current) {
      const rect = boardRef.current.getBoundingClientRect();
      const x = (e.clientX - rect.left - dragOffsets.x + boardRef.current.scrollLeft) / zoom;
      const y = (e.clientY - rect.top - dragOffsets.y + boardRef.current.scrollTop) / zoom;

      if (instanceId) {
        // Moving an existing instance
        const snapped = getSnappedPosition(x, y, instanceId);
        setInstances(instances.map(inst => 
          inst.id === instanceId ? { ...inst, x: snapped.x, y: snapped.y } : inst
        ));
      } else if (funcId) {
        // Creating a new instance from sidebar
        const snapped = getSnappedPosition(x, y, null);
        const newInstance: FunctionInstance = {
          id: `inst-${Date.now()}`,
          functionId: funcId,
          x: snapped.x,
          y: snapped.y,
          parentId: null
        };
        setInstances([...instances, newInstance]);
      }
      
      setDraggedFunctionId(null);
      setDraggedInstanceId(null);
      setDragPreview(null);
    }

    if (taskId) {
      setTasks(tasks.map(t => t.id === taskId ? { ...t, functionId: null } : t));
      setDraggedTaskId(null);
    }
  };

  const onDropOnFunction = (e: React.DragEvent, instanceId: string) => {
    e.stopPropagation();
    e.preventDefault();
    const taskId = e.dataTransfer.getData('taskId');
    if (taskId) {
      setTasks(tasks.map(t => t.id === taskId ? { ...t, functionId: instanceId } : t));
      setDraggedTaskId(null);
    }
  };

  const activeModalInstance = instances.find(inst => inst.id === activeModalInstanceId);
  const activeModalFunc = activeModalInstance ? functions.find(f => f.id === activeModalInstance.functionId) : null;

  const onDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';

    if ((draggedFunctionId || draggedInstanceId) && boardRef.current) {
      const rect = boardRef.current.getBoundingClientRect();
      const x = (e.clientX - rect.left - dragOffsets.x + boardRef.current.scrollLeft) / zoom;
      const y = (e.clientY - rect.top - dragOffsets.y + boardRef.current.scrollTop) / zoom;

      const snapped = getSnappedPosition(x, y, draggedInstanceId);
      setDragPreview(snapped);
    }
  };

  return (
    <>
      {isPreparingPrint && (
        <div className="fixed inset-0 z-[200] bg-white/80 backdrop-blur-sm flex flex-col items-center justify-center print:hidden">
          <Loader2 className="w-12 h-12 text-[#04357B] animate-spin mb-4" />
          <h2 className="text-xl font-bold text-[#04357B]">Print voorbereiden...</h2>
          <p className="text-slate-500">Het organogram wordt omgezet naar een afbeelding.</p>
        </div>
      )}
      
      <div className="flex h-screen bg-slate-50 font-sans text-slate-900 overflow-hidden print:hidden">
      {/* Sidebar */}
      <aside className="w-72 bg-white border-r border-slate-200 flex flex-col shadow-sm z-20 print:hidden">
        <div className="p-4 border-b border-slate-100 bg-slate-50/50">
          <h1 className="text-xl font-bold text-[#04357B] mb-4">Organogram werkvorm</h1>
          
          <div className="flex flex-col gap-2">
            {currentStep === 1 ? (
              <>
                <div className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-1">Stap 1: Structuur</div>
                <button 
                  onClick={addFunction}
                  className="flex items-center justify-center gap-2 bg-[#04357B] text-white py-2 px-4 rounded-lg hover:bg-[#032a61] transition-colors font-medium text-sm shadow-sm"
                >
                  <Plus size={18} /> Nieuwe Functie
                </button>
              </>
            ) : (
              <>
                <div className="text-xs font-bold text-slate-400 uppercase tracking-widest mb-1">Stap 2: Taken</div>
                <div className="flex flex-col gap-2">
                  <button 
                    onClick={addTask}
                    className="flex items-center justify-center gap-2 bg-[#04357B] text-white py-2 px-4 rounded-lg hover:bg-[#032a61] transition-colors font-medium text-sm shadow-sm"
                  >
                    <Plus size={18} /> Nieuwe Taak
                  </button>
                  <button 
                    onClick={() => fileInputRef.current?.click()}
                    className="flex items-center justify-center gap-2 bg-white border border-slate-200 text-slate-700 py-2 px-4 rounded-lg hover:bg-slate-50 transition-colors font-medium text-sm shadow-sm"
                  >
                    <Upload size={18} /> Importeer Excel
                  </button>
                  <input 
                    type="file" 
                    ref={fileInputRef} 
                    onChange={handleFileUpload} 
                    accept=".xlsx, .xls, .csv" 
                    className="hidden" 
                  />
                </div>
              </>
            )}
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-4 space-y-3">
          {currentStep === 1 ? (
            <>
              <h2 className="text-xs font-semibold text-slate-400 uppercase tracking-wider mb-2">Functies</h2>
              {functions.map((func, index) => (
                <div
                  key={func.id}
                  draggable
                  onDragStart={(e) => onDragStartFunction(e, func.id)}
                  onDragEnd={onDragEndFunction}
                  onDragOver={(e) => e.preventDefault()}
                  onDrop={(e) => onDropSidebar(e, index)}
                  className={cn(
                    "group relative bg-white border p-3 rounded-lg shadow-sm cursor-grab active:cursor-grabbing transition-all border-slate-200 hover:border-[#04357B] hover:shadow-md",
                    draggedFunctionId === func.id && "opacity-50"
                  )}
                >
                  <div className="flex items-center gap-2 flex-1 min-w-0">
                    <GripVertical size={16} className="shrink-0 text-slate-300 group-hover:text-[#04357B]" />
                    {editingId === func.id ? (
                      <input
                        autoFocus
                        className="bg-white border border-slate-200 text-sm px-1 rounded w-full outline-none"
                        defaultValue={func.name}
                        onBlur={(e) => updateFunctionName(func.id, e.target.value)}
                        onKeyDown={(e) => e.key === 'Enter' && updateFunctionName(func.id, e.currentTarget.value)}
                      />
                    ) : (
                      <div className="flex flex-col min-w-0">
                        <span 
                          className="font-medium text-sm truncate cursor-text"
                          onDoubleClick={() => setEditingId(func.id)}
                        >
                          {func.name}
                        </span>
                        {instances.some(inst => inst.functionId === func.id) && (
                          <span className="text-[9px] text-blue-500 font-bold uppercase tracking-tighter">
                            {instances.filter(inst => inst.functionId === func.id).length}x op bord
                          </span>
                        )}
                      </div>
                    )}
                  </div>
                  <button 
                    onClick={(e) => {
                      e.stopPropagation();
                      removeFunction(func.id);
                    }}
                    className="absolute top-1 right-1 p-1 text-slate-300 hover:text-red-500 opacity-0 group-hover:opacity-100 transition-opacity"
                  >
                    <X size={14} />
                  </button>
                </div>
              ))}
              {functions.length === 0 && (
                <p className="text-xs text-slate-400 italic text-center py-4">Geen functies aangemaakt</p>
              )}
            </>
          ) : (
            <>
              <div className="flex items-center justify-between mb-2">
                <h2 className="text-xs font-semibold text-slate-400 uppercase tracking-wider">Onverdeelde Taken</h2>
                <span className="bg-slate-100 text-slate-600 text-[10px] font-bold px-2 py-1 rounded-full">
                  {tasks.filter(t => t.functionId === null).length}
                </span>
              </div>
              {tasks.filter(t => t.functionId === null).map((task: Task) => (
                <TaskCard 
                  key={task.id} 
                  task={task} 
                  onDragStart={onDragStartTask}
                  onEdit={(id: string, field: 'name' | 'owner') => {
                    setEditingId(id);
                    setEditingField(field);
                  }}
                  isEditing={editingId === task.id}
                  editingField={editingField}
                  onUpdateName={updateTaskName}
                  onUpdateOwner={updateTaskOwner}
                  onUpdateEnergy={updateTaskEnergy}
                  onRemove={removeTask}
                />
              ))}
              {tasks.filter(t => t.functionId === null).length === 0 && (
                <p className="text-xs text-slate-400 italic text-center py-4">Alle taken zijn verdeeld</p>
              )}
            </>
          )}
        </div>

        <div className="p-4 border-t border-slate-100 bg-slate-50/50 flex gap-2">
          <button 
            onClick={handlePrint}
            className="flex-1 flex items-center justify-center gap-2 bg-white border border-slate-200 text-slate-600 py-2 rounded-lg hover:bg-slate-50 transition-colors text-xs font-medium"
          >
            <Printer size={14} /> Printen
          </button>
          <button 
            onClick={resetData}
            className="flex-1 flex items-center justify-center gap-2 bg-white border border-slate-200 text-slate-600 py-2 rounded-lg hover:bg-slate-50 transition-colors text-xs font-medium"
          >
            <RotateCcw size={14} /> Reset
          </button>
        </div>
      </aside>

      {/* Main Board */}
      <main className="flex-1 flex flex-col relative overflow-hidden">
        {/* Board Header */}
        <div className="bg-white border-b border-slate-200 p-4 flex justify-between items-center z-10 print:hidden">
          <div className="flex items-center gap-4">
            <div className="flex items-center gap-2">
              <div className={cn(
                "w-8 h-8 rounded-full flex items-center justify-center text-xs font-bold transition-colors",
                currentStep === 1 ? "bg-[#04357B] text-white" : "bg-green-100 text-green-700"
              )}>
                1
              </div>
              <span className={cn("text-sm font-bold", currentStep === 1 ? "text-[#04357B]" : "text-slate-400")}>Structuur</span>
            </div>
            <div className="w-8 h-px bg-slate-200" />
            <div className="flex items-center gap-2">
              <div className={cn(
                "w-8 h-8 rounded-full flex items-center justify-center text-xs font-bold transition-colors",
                currentStep === 2 ? "bg-[#04357B] text-white" : "bg-slate-100 text-slate-400"
              )}>
                2
              </div>
              <span className={cn("text-sm font-bold", currentStep === 2 ? "text-[#04357B]" : "text-slate-400")}>Taken</span>
            </div>
          </div>
          
          <div className="flex items-center gap-4">
            {currentStep === 1 ? (
              <button 
                onClick={() => setCurrentStep(2)}
                disabled={instances.length === 0}
                className="bg-[#04357B] text-white py-2 px-6 rounded-lg hover:bg-[#032a61] disabled:opacity-50 disabled:cursor-not-allowed transition-all font-bold text-sm shadow-md flex items-center gap-2"
              >
                Volgende: Taken verdelen <Plus size={18} className="rotate-45" />
              </button>
            ) : (
              <button 
                onClick={() => setCurrentStep(1)}
                className="bg-white border border-[#04357B] text-[#04357B] py-2 px-6 rounded-lg hover:bg-slate-50 transition-all font-bold text-sm shadow-sm"
              >
                Terug naar structuur
              </button>
            )}
            
            <div className="w-px h-6 bg-slate-200 mx-2" />
            
            {/* Zoom Controls */}
            <div className="flex items-center bg-slate-100 rounded-lg p-1 gap-1">
              <button 
                onClick={() => setZoom(Math.max(zoom - 0.1, 0.4))}
                className="p-1.5 hover:bg-white rounded transition-colors text-slate-600"
                title="Uitzoomen"
              >
                <ZoomOut size={16} />
              </button>
              <button 
                onClick={() => setZoom(1)}
                className="px-2 py-1 hover:bg-white rounded transition-colors text-[10px] font-bold text-slate-600 min-w-[45px] text-center"
                title="Reset Zoom"
              >
                {Math.round(zoom * 100)}%
              </button>
              <button 
                onClick={() => setZoom(Math.min(zoom + 0.1, 2))}
                className="p-1.5 hover:bg-white rounded transition-colors text-slate-600"
                title="Inzoomen"
              >
                <ZoomIn size={16} />
              </button>
            </div>
          </div>
        </div>

        {/* The Canvas */}
        <div 
          ref={boardRef}
          onDragOver={onDragOver}
          onDrop={onDropOnBoard}
          className="flex-1 relative overflow-auto p-12 bg-[radial-gradient(#e5e7eb_1px,transparent_1px)] [background-size:24px_24px] print:p-0"
        >
          <div 
            ref={innerBoardRef}
            style={{ 
              transform: `scale(${zoom})`, 
              transformOrigin: '0 0',
              width: '100%',
              height: '100%',
              minWidth: '3000px',
              minHeight: '3000px',
              backgroundImage: 'radial-gradient(#cbd5e1 1px, transparent 1px)',
              backgroundSize: '40px 40px'
            }}
            className="relative bg-slate-50/50"
          >
            {/* Connection Lines SVG Layer */}
            <svg className="absolute inset-0 w-full h-full pointer-events-none z-0 overflow-visible">
              {/* Group instances by parentId to draw tree-style (fork) lines */}
              {Array.from(new Set(instances.filter(inst => inst.parentId).map(inst => inst.parentId))).map(parentId => {
                const parent = instances.find(p => p.id === parentId);
                if (!parent) return null;

                const children = instances.filter(inst => inst.parentId === parentId);
                if (children.length === 0) return null;

                // Calculate parent connection point (bottom center)
                const startX = parent.x + 100; 
                const startY = parent.y + (currentStep === 1 ? 110 : 60); 

                // Find the vertical midpoint between parent and the highest child
                const minYChild = Math.min(...children.map(c => c.y));
                const midY = startY + (minYChild - startY) / 2;

                // Calculate horizontal range for the bridge line
                const childCenters = children.map(c => c.x + 100);
                const minX = Math.min(startX, ...childCenters);
                const maxX = Math.max(startX, ...childCenters);

                return (
                  <g key={`tree-group-${parentId}`}>
                    {/* Vertical line from parent down to the bridge level */}
                    <line 
                      x1={startX} y1={startY} 
                      x2={startX} y2={midY} 
                      stroke="#04357B" strokeWidth="2" 
                      className="opacity-60"
                    />
                    
                    {/* Horizontal bridge line connecting parent vertical to all children verticals */}
                    <line 
                      x1={minX} y1={midY} 
                      x2={maxX} y2={midY} 
                      stroke="#04357B" strokeWidth="2" 
                      className="opacity-60"
                    />
                    
                    {/* Vertical lines down to each child with arrowheads */}
                    {children.map(child => {
                      const endX = child.x + 100;
                      const endY = child.y;
                      
                      return (
                        <g key={`child-link-${child.id}`}>
                          <line 
                            x1={endX} y1={midY} 
                            x2={endX} y2={endY} 
                            stroke="#04357B" strokeWidth="2" 
                            className="opacity-60"
                          />
                          {/* Arrowhead at the child top */}
                          <path 
                            d={`M ${endX - 5} ${endY - 8} L ${endX} ${endY} L ${endX + 5} ${endY - 8}`}
                            stroke="#04357B"
                            strokeWidth="2"
                            fill="none"
                            className="opacity-60"
                          />
                        </g>
                      );
                    })}
                  </g>
                );
              })}
            </svg>

            {/* Functions on Board */}
            {dragPreview && (draggedFunctionId || draggedInstanceId) && (
              <>
                <div 
                  className="absolute border-2 border-[#04357B]/30 bg-[#04357B]/5 rounded-xl pointer-events-none z-50 flex items-center justify-center"
                  style={{
                    left: dragPreview.x,
                    top: dragPreview.y,
                    width: '200px',
                    height: currentStep === 1 ? '110px' : '60px',
                    borderStyle: 'dashed'
                  }}
                >
                  <div className="text-[#04357B]/40 font-bold text-[10px] uppercase tracking-widest">Landingsplek</div>
                </div>
                
                {/* Snap Alignment Lines */}
                {instances.filter(inst => inst.id !== draggedInstanceId).map(inst => {
                  const isAlignedY = Math.abs(dragPreview.y - inst.y) < 2;
                  const isAlignedX = Math.abs(dragPreview.x - inst.x) < 2;
                  
                  if (!isAlignedY && !isAlignedX) return null;
                  
                  return (
                    <div 
                      key={`snap-line-${inst.id}`}
                      className="absolute border-[#04357B]/20 pointer-events-none z-40"
                      style={{
                        left: isAlignedX ? inst.x + 100 : 0,
                        top: isAlignedY ? inst.y + (currentStep === 1 ? 55 : 30) : 0,
                        width: isAlignedY ? '5000px' : '1px',
                        height: isAlignedX ? '5000px' : '1px',
                        borderStyle: 'dotted',
                        borderWidth: isAlignedY ? '1px 0 0 0' : '0 0 0 1px',
                        transform: isAlignedY ? 'translateX(-2500px)' : 'translateY(-2500px)'
                      }}
                    />
                  );
                })}
              </>
            )}
            {instances.map(inst => {
              const func = functions.find(f => f.id === inst.functionId);
              if (!func) return null;
              
              return (
                <div
                  key={inst.id}
                  style={{ 
                    position: 'absolute', 
                    left: inst.x, 
                    top: inst.y,
                    width: '200px'
                  }}
                  draggable={currentStep === 1}
                  onDragStart={(e) => onDragStartFunction(e, inst.id, true)}
                  onDragEnd={onDragEndFunction}
                  onDragOver={onDragOver}
                  onDrop={(e) => {
                    if (currentStep === 2) {
                      onDropOnFunction(e, inst.id);
                    }
                  }}
                  className={cn(
                    "group bg-white rounded-xl shadow-lg border border-slate-200 overflow-hidden z-10 hover:shadow-xl transition-shadow",
                    currentStep === 2 && "shadow-md",
                    draggedTaskId && currentStep === 2 ? "ring-2 ring-[#04357B] ring-offset-2" : ""
                  )}
                >
                  {/* Function Header */}
                  <div className="bg-[#04357B] p-3 flex flex-col gap-2 cursor-move">
                    <div className="flex justify-between items-center">
                      {editingId === func.id ? (
                        <input
                          autoFocus
                          className="bg-white/10 text-white font-bold text-sm px-2 py-1 rounded w-full outline-none border border-white/20"
                          defaultValue={func.name}
                          onBlur={(e) => updateFunctionName(func.id, e.target.value)}
                          onKeyDown={(e) => e.key === 'Enter' && updateFunctionName(func.id, e.currentTarget.value)}
                        />
                      ) : (
                        <h3 
                          className="text-white font-bold text-sm truncate flex-1"
                          onDoubleClick={() => setEditingId(func.id)}
                        >
                          {func.name}
                        </h3>
                      )}
                      <div className="flex items-center gap-1 ml-2">
                        {currentStep === 1 && (
                          <button 
                            onClick={(e) => {
                              e.stopPropagation();
                              removeFromBoard(inst.id);
                            }}
                            className="text-white/50 hover:text-white transition-colors"
                            title="Van bord verwijderen"
                          >
                            <X size={16} />
                          </button>
                        )}
                      </div>
                    </div>
  
                    {/* Parent Selector in Step 1 */}
                    {currentStep === 1 && (
                      <div className="flex items-center gap-2">
                        <span className="text-[10px] text-white/60 uppercase font-bold">Rapporteert aan:</span>
                        <select 
                          className="bg-white/10 text-white text-[10px] rounded px-1 outline-none border border-white/20 flex-1"
                          value={inst.parentId || ''}
                          onChange={(e) => updateInstanceParent(inst.id, e.target.value || null)}
                        >
                          <option value="" className="text-slate-900">Geen (Top)</option>
                          {instances
                            .filter(p => p.id !== inst.id)
                            .map(p => {
                              const pFunc = functions.find(f => f.id === p.functionId);
                              return (
                                <option key={p.id} value={p.id} className="text-slate-900">
                                  {pFunc?.name || 'Onbekend'}
                                </option>
                              );
                            })
                          }
                        </select>
                      </div>
                    )}
                  </div>
  
                  {/* Function Body / Compact View */}
                  <div 
                    className={cn(
                      "p-3 flex items-center justify-between transition-colors",
                      draggedTaskId && currentStep === 2 ? "bg-blue-50/50" : "bg-white",
                      currentStep === 1 && "bg-slate-50/10"
                    )}
                  >
                    <div className="flex items-center gap-2">
                      <div className="bg-slate-100 px-2 py-1 rounded text-[10px] font-bold text-slate-500 uppercase tracking-wider">
                        {tasks.filter(t => t.functionId === inst.id).length} taken
                      </div>
                    </div>
                    
                    {currentStep === 2 && (
                      <button 
                        onClick={() => setActiveModalInstanceId(inst.id)}
                        className="text-[10px] font-bold text-[#04357B] hover:underline uppercase tracking-widest"
                      >
                        Beheer taken
                      </button>
                    )}
                    
                    {currentStep === 1 && (
                      <GripVertical size={16} className="text-slate-200" />
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Task Management Modal */}
        <AnimatePresence>
          {activeModalInstanceId && activeModalInstance && activeModalFunc && (
            <div className="fixed inset-0 z-[100] flex items-center justify-center p-4">
              <motion.div 
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                onClick={() => setActiveModalInstanceId(null)}
                className="absolute inset-0 bg-slate-900/60 backdrop-blur-sm"
              />
              <motion.div 
                initial={{ opacity: 0, scale: 0.95, y: 20 }}
                animate={{ opacity: 1, scale: 1, y: 0 }}
                exit={{ opacity: 0, scale: 0.95, y: 20 }}
                className="relative w-full max-w-5xl bg-white rounded-2xl shadow-2xl overflow-hidden flex flex-col max-h-[85vh]"
              >
                <div className="bg-[#04357B] p-6 text-white flex justify-between items-center shrink-0">
                  <div>
                    <h2 className="text-2xl font-bold">{activeModalFunc.name}</h2>
                    <p className="text-white/60 text-sm font-medium uppercase tracking-widest mt-1">Taken verdelen & beheren</p>
                  </div>
                  <button 
                    onClick={() => setActiveModalInstanceId(null)}
                    className="p-2 hover:bg-white/10 rounded-full transition-colors"
                  >
                    <X size={24} />
                  </button>
                </div>

                <div className="flex-1 flex overflow-hidden">
                  {/* Left Column: Unassigned Tasks */}
                  <div className="w-1/3 border-r border-slate-100 flex flex-col bg-slate-50/50">
                    <div className="p-4 border-b border-slate-100 flex items-center justify-between bg-white">
                      <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest">Nog te verdelen</h3>
                      <span className="bg-slate-100 text-slate-600 text-[10px] font-bold px-2 py-1 rounded-full">
                        {tasks.filter(t => !t.functionId).length}
                      </span>
                    </div>
                    <div 
                      className="flex-1 overflow-y-auto p-4 space-y-3"
                      onDragOver={(e) => {
                        e.preventDefault();
                        e.dataTransfer.dropEffect = 'move';
                      }}
                      onDrop={(e) => {
                        e.preventDefault();
                        const taskId = e.dataTransfer.getData('taskId');
                        if (taskId) unassignTask(taskId);
                      }}
                    >
                      {tasks.filter(t => !t.functionId).map((task: Task) => (
                        <TaskCard 
                          key={task.id} 
                          task={task} 
                          onDragStart={onDragStartTask}
                          onEdit={(id: string, field: 'name' | 'owner') => {
                            setEditingId(id);
                            setEditingField(field);
                          }}
                          isEditing={editingId === task.id}
                          editingField={editingField}
                          onUpdateName={updateTaskName}
                          onUpdateOwner={updateTaskOwner}
                          onUpdateEnergy={updateTaskEnergy}
                          onRemove={removeTask}
                        />
                      ))}
                      {tasks.filter(t => !t.functionId).length === 0 && (
                        <div className="flex flex-col items-center justify-center py-12 opacity-40">
                          <p className="text-xs font-medium text-slate-400">Alle taken zijn verdeeld!</p>
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Right Column: Assigned Tasks (Dropzone) */}
                  <div 
                    className={cn(
                      "flex-1 overflow-y-auto p-6 space-y-4 transition-colors",
                      draggedTaskId ? "bg-blue-50/30 ring-4 ring-inset ring-blue-100" : "bg-white"
                    )}
                    onDragOver={(e) => {
                      e.preventDefault();
                      e.dataTransfer.dropEffect = 'move';
                    }}
                    onDrop={(e) => onDropOnFunction(e, activeModalInstanceId)}
                  >
                    <div className="flex items-center justify-between mb-2">
                      <h3 className="text-xs font-bold text-slate-400 uppercase tracking-widest">Toegewezen aan {activeModalFunc.name}</h3>
                      <span className="bg-[#04357B]/10 text-[#04357B] text-[10px] font-bold px-2 py-1 rounded-full">
                        {tasks.filter(t => t.functionId === activeModalInstanceId).length} totaal
                      </span>
                    </div>

                    <AnimatePresence mode="popLayout">
                      {tasks.filter(t => t.functionId === activeModalInstanceId).map((task: Task) => (
                        <TaskCard 
                          key={task.id} 
                          task={task} 
                          onDragStart={onDragStartTask}
                          onEdit={(id: string, field: 'name' | 'owner') => {
                            setEditingId(id);
                            setEditingField(field);
                          }}
                          isEditing={editingId === task.id}
                          editingField={editingField}
                          onUpdateName={updateTaskName}
                          onUpdateOwner={updateTaskOwner}
                          onUpdateEnergy={updateTaskEnergy}
                          onRemove={unassignTask}
                        />
                      ))}
                    </AnimatePresence>

                    {tasks.filter(t => t.functionId === activeModalInstanceId).length === 0 && (
                      <div className="flex flex-col items-center justify-center py-12 border-2 border-dashed border-slate-200 rounded-xl bg-slate-50/50">
                        <div className="w-12 h-12 bg-white rounded-full flex items-center justify-center shadow-sm mb-3">
                          <Plus className="text-slate-300" />
                        </div>
                        <p className="text-slate-400 font-medium">Sleep taken naar hier</p>
                        <p className="text-slate-300 text-xs mt-1">Vanuit de linkerlijst of de zijbalk</p>
                      </div>
                    )}
                  </div>
                </div>

                <div className="p-6 bg-slate-50 border-t border-slate-100 flex justify-end shrink-0">
                  <button 
                    onClick={() => setActiveModalInstanceId(null)}
                    className="bg-[#04357B] text-white px-8 py-2 rounded-xl font-bold hover:bg-[#032a61] transition-colors shadow-lg"
                  >
                    Klaar
                  </button>
                </div>
              </motion.div>
            </div>
          )}
        </AnimatePresence>
      </main>
    </div>

      {/* Print Layout */}
      <div className="hidden print:block bg-white text-black p-8">
        {instances.length > 0 && (() => {
          const minX = Math.min(...instances.map(i => i.x)) - 40;
          const minY = Math.min(...instances.map(i => i.y)) - 40;
          const maxX = Math.max(...instances.map(i => i.x)) + 250;
          const maxY = Math.max(...instances.map(i => i.y)) + 150;
          const printWidth = Math.max(maxX - minX, 1);
          const printHeight = Math.max(maxY - minY, 1);
          const scaleX = 700 / printWidth;
          const scaleY = 950 / printHeight;
          const printScale = Math.min(scaleX, scaleY, 1);

          return (
            <div className="break-after-page">
              <h1 className="text-3xl font-bold mb-6 text-[#04357B]">Organogram</h1>
              <div 
                className="relative overflow-hidden"
                style={{ 
                  width: '100%', 
                  height: `${printHeight * printScale}px`,
                }}
              >
                <div 
                  style={{ 
                    position: 'absolute',
                    transform: `scale(${printScale})`, 
                    transformOrigin: '0 0',
                    left: 0,
                    top: 0,
                    width: printWidth,
                    height: printHeight
                  }}
                >
                  <div style={{ position: 'absolute', left: -minX, top: -minY, width: '100%', height: '100%' }}>
                    {/* SVG Lines */}
                    <svg className="absolute inset-0 w-full h-full pointer-events-none z-0 overflow-visible">
                      {Array.from(new Set(instances.filter(inst => inst.parentId).map(inst => inst.parentId))).map(parentId => {
                        const parent = instances.find(i => i.id === parentId);
                        if (!parent) return null;
                        const children = instances.filter(i => i.parentId === parentId);
                        if (children.length === 0) return null;

                        const startX = parent.x + 100; 
                        const startY = parent.y + 110; 

                        const minYChild = Math.min(...children.map(c => c.y));
                        const midY = startY + (minYChild - startY) / 2;

                        const childCenters = children.map(c => c.x + 100);
                        const bridgeMinX = Math.min(startX, ...childCenters);
                        const bridgeMaxX = Math.max(startX, ...childCenters);

                        return (
                          <g key={`print-tree-${parentId}`}>
                            <line 
                              x1={startX} y1={startY} 
                              x2={startX} y2={midY} 
                              stroke="#04357B" strokeWidth="2" 
                              className="opacity-60"
                            />
                            <line 
                              x1={bridgeMinX} y1={midY} 
                              x2={bridgeMaxX} y2={midY} 
                              stroke="#04357B" strokeWidth="2" 
                              className="opacity-60"
                            />
                            {children.map(child => {
                              const endX = child.x + 100;
                              const endY = child.y;
                              return (
                                <g key={`print-child-${child.id}`}>
                                  <line 
                                    x1={endX} y1={midY} 
                                    x2={endX} y2={endY} 
                                    stroke="#04357B" strokeWidth="2" 
                                    className="opacity-60"
                                  />
                                  <path 
                                    d={`M ${endX - 5} ${endY - 8} L ${endX} ${endY} L ${endX + 5} ${endY - 8}`}
                                    stroke="#04357B"
                                    strokeWidth="2"
                                    fill="none"
                                    className="opacity-60"
                                  />
                                </g>
                              );
                            })}
                          </g>
                        );
                      })}
                    </svg>

                    {/* Instances */}
                    {instances.map(inst => {
                      const funcDef = functions.find(f => f.id === inst.functionId);
                      if (!funcDef) return null;

                      return (
                        <div
                          key={`print-${inst.id}`}
                          style={{ left: inst.x, top: inst.y, width: '200px' }}
                          className="absolute bg-white rounded-xl shadow-sm border border-slate-300 flex flex-col overflow-hidden"
                        >
                          <div className="bg-[#04357B] p-3 text-white flex justify-between items-start">
                            <div className="font-bold text-sm leading-tight pr-4">{funcDef.name}</div>
                          </div>
                          <div className="p-3 flex items-center justify-between bg-white">
                            <div className="bg-slate-100 px-2 py-1 rounded text-[10px] font-bold text-slate-500 uppercase tracking-wider">
                              {tasks.filter(t => t.functionId === inst.id).length} taken
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>
            </div>
          );
        })()}

        <div>
          <h1 className="text-3xl font-bold mb-6 text-[#04357B]">Bijlage: Taken per Functie</h1>
          
          {instances.map(inst => {
            const funcDef = functions.find(f => f.id === inst.functionId);
            const instTasks = tasks.filter(t => t.functionId === inst.id);
            
            if (instTasks.length === 0) return null;

            return (
              <div key={inst.id} className="mb-8 break-inside-avoid">
                <h2 className="text-xl font-bold border-b-2 border-slate-200 pb-2 mb-4">{funcDef?.name || 'Onbekende Functie'}</h2>
                <table className="w-full text-sm text-left">
                  <thead>
                    <tr className="bg-slate-100">
                      <th className="p-2 font-semibold">Taak</th>
                      <th className="p-2 font-semibold w-48">Eigenaar</th>
                      <th className="p-2 font-semibold w-24">Energie</th>
                    </tr>
                  </thead>
                  <tbody>
                    {instTasks.map(task => (
                      <tr key={task.id} className="border-b border-slate-100">
                        <td className="p-2">{task.name}</td>
                        <td className="p-2">{task.owner}</td>
                        <td className="p-2">
                          <span className="px-2 py-1 rounded text-[10px] font-bold" style={{ backgroundColor: ENERGY_COLORS[task.energy] + '20', color: ENERGY_COLORS[task.energy] }}>
                            {task.energy}
                          </span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            );
          })}

          {/* Unassigned Tasks */}
          {tasks.filter(t => !t.functionId).length > 0 && (
            <div className="mb-8 break-inside-avoid">
              <h2 className="text-xl font-bold border-b-2 border-slate-200 pb-2 mb-4 text-slate-500">Onverdeelde Taken</h2>
              <table className="w-full text-sm text-left">
                <thead>
                  <tr className="bg-slate-100">
                    <th className="p-2 font-semibold">Taak</th>
                    <th className="p-2 font-semibold w-48">Eigenaar</th>
                    <th className="p-2 font-semibold w-24">Energie</th>
                  </tr>
                </thead>
                <tbody>
                  {tasks.filter(t => !t.functionId).map(task => (
                    <tr key={task.id} className="border-b border-slate-100">
                      <td className="p-2">{task.name}</td>
                      <td className="p-2">{task.owner}</td>
                      <td className="p-2">
                        <span className="px-2 py-1 rounded text-[10px] font-bold" style={{ backgroundColor: ENERGY_COLORS[task.energy] + '20', color: ENERGY_COLORS[task.energy] }}>
                          {task.energy}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>
    </>
  );
}

interface TaskCardProps {
  key?: string | number;
  task: Task;
  onDragStart: (e: React.DragEvent, id: string) => void;
  onEdit: (id: string, field: 'name' | 'owner') => void;
  isEditing: boolean;
  editingField: 'name' | 'owner' | null;
  onUpdateName: (id: string, name: string) => void;
  onUpdateOwner: (id: string, owner: string) => void;
  onUpdateEnergy: (id: string, energy: EnergyScore) => void;
  onRemove: (id: string) => void;
}

function TaskCard({ 
  task, 
  onDragStart, 
  onEdit, 
  isEditing, 
  editingField,
  onUpdateName, 
  onUpdateOwner,
  onUpdateEnergy,
  onRemove
}: TaskCardProps) {
  const [showEnergyMenu, setShowEnergyMenu] = useState(false);

  return (
    <motion.div
      layout
      initial={{ opacity: 0, scale: 0.9 }}
      animate={{ opacity: 1, scale: 1 }}
      exit={{ opacity: 0, scale: 0.9 }}
      draggable
      onDragStart={(e) => onDragStart(e, task.id)}
      className="group relative bg-white border border-slate-200 rounded-lg shadow-sm cursor-grab active:cursor-grabbing hover:shadow-md transition-all overflow-hidden flex"
    >
      {/* Energy Indicator Bar */}
      <div 
        className="w-1.5 shrink-0" 
        style={{ backgroundColor: ENERGY_COLORS[task.energy] }}
      />

      <div className="p-3 flex-1 min-w-0">
        {/* Task Name */}
        {isEditing && editingField === 'name' ? (
          <textarea
            autoFocus
            className="w-full text-xs font-semibold bg-slate-50 border border-slate-200 rounded p-1 outline-none resize-none"
            defaultValue={task.name}
            onBlur={(e) => onUpdateName(task.id, e.target.value)}
            onKeyDown={(e) => e.key === 'Enter' && onUpdateName(task.id, e.currentTarget.value)}
          />
        ) : (
          <h4 
            className="text-xs font-semibold text-slate-800 leading-tight mb-2 line-clamp-2"
            onDoubleClick={() => onEdit(task.id, 'name')}
          >
            {task.name}
          </h4>
        )}

        <div className="flex items-center justify-between gap-2">
          {/* Owner */}
          <div className="flex items-center gap-1 min-w-0 flex-1">
            <User size={10} className="text-slate-400 shrink-0" />
            {isEditing && editingField === 'owner' ? (
              <input
                autoFocus
                className="w-full text-[10px] bg-slate-50 border border-slate-200 rounded px-1 outline-none"
                defaultValue={task.owner}
                onBlur={(e) => onUpdateOwner(task.id, e.target.value)}
                onKeyDown={(e) => e.key === 'Enter' && onUpdateOwner(task.id, e.currentTarget.value)}
              />
            ) : (
              <span 
                className="text-[10px] text-slate-500 truncate"
                onDoubleClick={() => onEdit(task.id, 'owner')}
              >
                {task.owner}
              </span>
            )}
          </div>

          {/* Energy Selector */}
          <div className="relative shrink-0">
            <button 
              onClick={() => setShowEnergyMenu(!showEnergyMenu)}
              className="flex items-center gap-0.5 px-1.5 py-0.5 rounded bg-slate-50 border border-slate-100 hover:bg-slate-100 transition-colors"
            >
              <Zap size={10} style={{ color: ENERGY_COLORS[task.energy] }} />
              <span className="text-[10px] font-bold" style={{ color: ENERGY_COLORS[task.energy] }}>{task.energy}</span>
              <ChevronDown size={8} className="text-slate-400" />
            </button>

            {showEnergyMenu && (
              <div className="absolute bottom-full right-0 mb-1 bg-white border border-slate-200 rounded-lg shadow-xl z-50 py-1 min-w-[60px]">
                {(Object.keys(ENERGY_COLORS) as EnergyScore[]).map(score => (
                  <button
                    key={score}
                    onClick={() => {
                      onUpdateEnergy(task.id, score);
                      setShowEnergyMenu(false);
                    }}
                    className="w-full text-left px-3 py-1 text-[10px] font-bold hover:bg-slate-50 transition-colors"
                    style={{ color: ENERGY_COLORS[score] }}
                  >
                    {score}
                  </button>
                ))}
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Remove Task Button */}
      <button 
        onClick={(e) => {
          e.stopPropagation();
          onRemove(task.id);
        }}
        className="absolute top-1 right-1 p-1 text-slate-300 hover:text-red-500 opacity-0 group-hover:opacity-100 transition-opacity"
      >
        <X size={12} />
      </button>
    </motion.div>
  );
}
