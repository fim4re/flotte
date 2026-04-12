import { useState, useCallback, useMemo, useRef } from 'react';
import * as XLSX from 'xlsx';
import html2canvas from 'html2canvas';
import { 
  Upload, 
  FileSpreadsheet, 
  AlertTriangle, 
  Battery, 
  Clock, 
  MapPin, 
  Activity,
  ChevronDown,
  ChevronUp,
  Search,
  Camera,
  CheckSquare,
  Square,
  Download
} from 'lucide-react';
import { Button } from '@/components/ui/button';
import { Card, CardContent, CardHeader, CardTitle } from '@/components/ui/card';
import { Alert, AlertDescription, AlertTitle } from '@/components/ui/alert';
import { Dialog, DialogContent, DialogHeader, DialogTitle } from '@/components/ui/dialog';
import { Badge } from '@/components/ui/badge';
import { Progress } from '@/components/ui/progress';
import { Input } from '@/components/ui/input';
import { ScrollArea } from '@/components/ui/scroll-area';
import { Separator } from '@/components/ui/separator';
import { Tabs, TabsList, TabsTrigger } from '@/components/ui/tabs';
import { Checkbox } from '@/components/ui/checkbox';
import type { SuiviExecutionRow, ExportFlotteRow, ChariotData, ChariotDetail, DepotGroup } from '@/types';
import './App.css';

function App() {
  const [suiviData, setSuiviData] = useState<SuiviExecutionRow[]>([]);
  const [flotteData, setFlotteData] = useState<ExportFlotteRow[]>([]);
  const [selectedChariot, setSelectedChariot] = useState<ChariotDetail | null>(null);
  const [dialogOpen, setDialogOpen] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [expandedDepots, setExpandedDepots] = useState<Set<string>>(new Set());
  const [activeTab, setActiveTab] = useState('all');
  const [selectedForExport, setSelectedForExport] = useState<Set<string>>(new Set());
  const [exportDialogOpen, setExportDialogOpen] = useState(false);
  const [currentExportDepot, setCurrentExportDepot] = useState<string>('');
  const exportRef = useRef<HTMLDivElement>(null);

  const parseSuiviExecution = useCallback((file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target?.result as ArrayBuffer);
      const workbook = XLSX.read(data, { type: 'array' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet) as SuiviExecutionRow[];
      setSuiviData(jsonData);
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const parseExportFlotte = useCallback((file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target?.result as ArrayBuffer);
      const workbook = XLSX.read(data, { type: 'array' });
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet) as ExportFlotteRow[];
      setFlotteData(jsonData);
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const handleSuiviUpload = useCallback((event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      parseSuiviExecution(file);
    }
  }, [parseSuiviExecution]);

  const handleFlotteUpload = useCallback((event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (file) {
      parseExportFlotte(file);
    }
  }, [parseExportFlotte]);

  const processChariotDetail = useCallback((chariotId: string): ChariotDetail | null => {
    const flotteRow = flotteData.find(row => row['Numéro de parc'] === chariotId);
    if (!flotteRow) return null;

    const lastUpdateStr = flotteRow['Date/Heure'];
    // Parse date format: "09/04/2026 19:18" (DD/MM/YYYY HH:mm)
    const [datePart, timePart] = lastUpdateStr.split(' ');
    const [day, month, year] = datePart.split('/').map(Number);
    const [hours, minutes] = timePart ? timePart.split(':').map(Number) : [0, 0];
    const lastUpdateDate = new Date(year, month - 1, day, hours, minutes);
    
    const now = new Date();
    const diffMs = now.getTime() - lastUpdateDate.getTime();
    const diffMinutes = Math.floor(diffMs / 60000);

    return {
      chariotId,
      battery: flotteRow['Batterie'] || 'N/A',
      lastUpdate: lastUpdateStr,
      status: flotteRow['Status'],
      position: flotteRow['Dernière Position'],
      vitesse: flotteRow['Vitesse (km/h)'],
      imei: flotteRow['Imei'],
      isStale: diffMinutes > 20,
      minutesSinceUpdate: diffMinutes
    };
  }, [flotteData]);

  const handleChariotClick = useCallback((chariotId: string) => {
    const detail = processChariotDetail(chariotId);
    if (detail) {
      setSelectedChariot(detail);
      setDialogOpen(true);
    }
  }, [processChariotDetail]);

  const depotGroups = useMemo((): DepotGroup[] => {
    const groups: { [key: string]: ChariotData[] } = {};

    suiviData.forEach(row => {
      const depot = row['Dépôt'] || 'Non assigné';
      if (!groups[depot]) {
        groups[depot] = [];
      }
      // Normalize taux from 0-10000 to 0-100%
      const rawTaux = row['Taux Conformité Circuit'] || 0;
      const normalizedTaux = Math.min(100, Math.max(0, rawTaux / 100));
      
      groups[depot].push({
        chariotId: row['Chariot'],
        depot,
        tauxExecution: normalizedTaux,
        statut: row['Statut'],
        circuit: row['Circuit Théorique'],
        secteur: row['secteur'],
        dateDebut: row['Date Début / Heure Début'],
        dateFin: row['Date Fin / Heure Fin']
      });
    });

    return Object.entries(groups).map(([depot, chariots]) => {
      const sortedChariots = chariots.sort((a, b) => b.tauxExecution - a.tauxExecution);
      const averageTaux = chariots.reduce((sum, c) => sum + c.tauxExecution, 0) / chariots.length;
      const conformeCount = chariots.filter(c => c.statut === 'Conforme').length;
      const constatCount = chariots.filter(c => c.statut === 'Constat').length;
      const enCoursCount = chariots.filter(c => c.statut === 'En cours').length;

      return {
        depot,
        chariots: sortedChariots,
        averageTaux,
        conformeCount,
        constatCount,
        enCoursCount
      };
    }).sort((a, b) => b.averageTaux - a.averageTaux);
  }, [suiviData]);

  const filteredDepots = useMemo(() => {
    let filtered = depotGroups;

    if (searchTerm) {
      filtered = filtered.filter(group => 
        group.depot.toLowerCase().includes(searchTerm.toLowerCase()) ||
        group.chariots.some(c => c.chariotId.toLowerCase().includes(searchTerm.toLowerCase()))
      );
    }

    if (activeTab === 'conforme') {
      filtered = filtered.map(g => ({...g, chariots: g.chariots.filter(c => c.statut === 'Conforme')})).filter(g => g.chariots.length > 0);
    } else if (activeTab === 'constat') {
      filtered = filtered.map(g => ({...g, chariots: g.chariots.filter(c => c.statut === 'Constat')})).filter(g => g.chariots.length > 0);
    } else if (activeTab === 'encours') {
      filtered = filtered.map(g => ({...g, chariots: g.chariots.filter(c => c.statut === 'En cours')})).filter(g => g.chariots.length > 0);
    }

    return filtered;
  }, [depotGroups, searchTerm, activeTab]);

  const toggleDepot = useCallback((depot: string) => {
    setExpandedDepots(prev => {
      const newSet = new Set(prev);
      if (newSet.has(depot)) {
        newSet.delete(depot);
      } else {
        newSet.add(depot);
      }
      return newSet;
    });
  }, []);

  const expandAll = useCallback(() => {
    setExpandedDepots(new Set(filteredDepots.map(d => d.depot)));
  }, [filteredDepots]);

  const collapseAll = useCallback(() => {
    setExpandedDepots(new Set());
  }, []);

  // Export functions
  const openExportDialog = useCallback((depot: string) => {
    setCurrentExportDepot(depot);
    setSelectedForExport(new Set());
    setExportDialogOpen(true);
  }, []);

  const toggleChariotSelection = useCallback((chariotId: string) => {
    setSelectedForExport(prev => {
      const newSet = new Set(prev);
      if (newSet.has(chariotId)) {
        newSet.delete(chariotId);
      } else {
        newSet.add(chariotId);
      }
      return newSet;
    });
  }, []);

  const selectAllInDepot = useCallback((chariots: ChariotData[]) => {
    setSelectedForExport(new Set(chariots.map(c => c.chariotId)));
  }, []);

  const deselectAll = useCallback(() => {
    setSelectedForExport(new Set());
  }, []);

  const exportAsImage = useCallback(async () => {
    if (exportRef.current) {
      const canvas = await html2canvas(exportRef.current, {
        backgroundColor: '#ffffff',
        scale: 2
      });
      const link = document.createElement('a');
      link.download = `chariots_${currentExportDepot.replace(/\s+/g, '_')}_${new Date().toISOString().split('T')[0]}.png`;
      link.href = canvas.toDataURL();
      link.click();
    }
  }, [currentExportDepot]);

  const getStatusBadge = (status: string) => {
    switch (status) {
      case 'Conforme':
        return <Badge className="bg-green-500 hover:bg-green-600">Conforme</Badge>;
      case 'Constat':
        return <Badge variant="secondary" className="bg-yellow-500 hover:bg-yellow-600 text-white">Constat</Badge>;
      case 'En cours':
        return <Badge className="bg-blue-500 hover:bg-blue-600">En cours</Badge>;
      default:
        return <Badge variant="outline">{status}</Badge>;
    }
  };

  const getBatteryColor = (battery: string) => {
    const val = parseInt(battery);
    if (isNaN(val)) return 'text-gray-500';
    if (val >= 80) return 'text-green-600';
    if (val >= 50) return 'text-yellow-600';
    return 'text-red-600';
  };

  const formatTimeAgo = (minutes: number) => {
    if (minutes < 60) return `il y a ${minutes} minutes`;
    if (minutes < 1440) return `il y a ${Math.floor(minutes / 60)} heures`;
    return `il y a ${Math.floor(minutes / 1440)} jours`;
  };

  // Get export data for current depot
  const currentDepotData = useMemo(() => {
    const depot = depotGroups.find(d => d.depot === currentExportDepot);
    if (!depot) return [];
    return depot.chariots
      .filter(c => selectedForExport.has(c.chariotId))
      .map(c => {
        const detail = flotteData.find(f => f['Numéro de parc'] === c.chariotId);
        const lastUpdateStr = detail?.['Date/Heure'] || '';
        let minutesSinceUpdate = 0;
        
        if (lastUpdateStr) {
          const [datePart, timePart] = lastUpdateStr.split(' ');
          const [day, month, year] = datePart.split('/').map(Number);
          const [hours, minutes] = timePart ? timePart.split(':').map(Number) : [0, 0];
          const lastUpdateDate = new Date(year, month - 1, day, hours, minutes);
          minutesSinceUpdate = Math.floor((new Date().getTime() - lastUpdateDate.getTime()) / 60000);
        }
        
        return {
          ...c,
          battery: detail?.['Batterie'] || 'N/A',
          lastUpdate: lastUpdateStr,
          minutesSinceUpdate
        };
      });
  }, [depotGroups, currentExportDepot, selectedForExport, flotteData]);

  return (
    <div className="min-h-screen bg-gray-50">
      <header className="bg-white border-b shadow-sm sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 py-4">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="p-2 bg-blue-600 rounded-lg">
                <Activity className="w-6 h-6 text-white" />
              </div>
              <div>
                <h1 className="text-2xl font-bold text-gray-900">Chariot Fleet Manager</h1>
                <p className="text-sm text-gray-500">Suivi des chariots par dépôt</p>
              </div>
            </div>
            <div className="flex items-center gap-4">
              <div className="text-right">
                <p className="text-sm font-medium text-gray-700">{suiviData.length} chariots</p>
                <p className="text-xs text-gray-500">{flotteData.length} enregistrements flotte</p>
              </div>
            </div>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 py-6">
        {/* Upload Section */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-6">
          <Card>
            <CardHeader className="pb-3">
              <CardTitle className="text-sm font-medium flex items-center gap-2">
                <FileSpreadsheet className="w-4 h-4" />
                Fichier Suivi Exécution
              </CardTitle>
            </CardHeader>
            <CardContent>
              <label className="flex flex-col items-center justify-center w-full h-24 border-2 border-dashed border-gray-300 rounded-lg cursor-pointer hover:bg-gray-50 hover:border-gray-400 transition-colors">
                <div className="flex flex-col items-center justify-center pt-5 pb-6">
                  <Upload className="w-6 h-6 text-gray-400 mb-2" />
                  <p className="text-xs text-gray-500">Cliquez pour uploader</p>
                </div>
                <input type="file" accept=".xlsx,.xls" className="hidden" onChange={handleSuiviUpload} />
              </label>
              {suiviData.length > 0 && (
                <p className="text-xs text-green-600 mt-2 text-center">{suiviData.length} lignes chargées</p>
              )}
            </CardContent>
          </Card>

          <Card>
            <CardHeader className="pb-3">
              <CardTitle className="text-sm font-medium flex items-center gap-2">
                <FileSpreadsheet className="w-4 h-4" />
                Fichier Export Flotte
              </CardTitle>
            </CardHeader>
            <CardContent>
              <label className="flex flex-col items-center justify-center w-full h-24 border-2 border-dashed border-gray-300 rounded-lg cursor-pointer hover:bg-gray-50 hover:border-gray-400 transition-colors">
                <div className="flex flex-col items-center justify-center pt-5 pb-6">
                  <Upload className="w-6 h-6 text-gray-400 mb-2" />
                  <p className="text-xs text-gray-500">Cliquez pour uploader</p>
                </div>
                <input type="file" accept=".xlsx,.xls" className="hidden" onChange={handleFlotteUpload} />
              </label>
              {flotteData.length > 0 && (
                <p className="text-xs text-green-600 mt-2 text-center">{flotteData.length} lignes chargées</p>
              )}
            </CardContent>
          </Card>
        </div>

        {/* Dashboard */}
        {suiviData.length > 0 && (
          <>
            {/* Stats Overview */}
            <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
              <Card>
                <CardContent className="pt-4">
                  <p className="text-2xl font-bold">{suiviData.length}</p>
                  <p className="text-xs text-gray-500">Total Chariots</p>
                </CardContent>
              </Card>
              <Card>
                <CardContent className="pt-4">
                  <p className="text-2xl font-bold text-green-600">
                    {suiviData.filter(r => r['Statut'] === 'Conforme').length}
                  </p>
                  <p className="text-xs text-gray-500">Conforme</p>
                </CardContent>
              </Card>
              <Card>
                <CardContent className="pt-4">
                  <p className="text-2xl font-bold text-yellow-600">
                    {suiviData.filter(r => r['Statut'] === 'Constat').length}
                  </p>
                  <p className="text-xs text-gray-500">Constat</p>
                </CardContent>
              </Card>
              <Card>
                <CardContent className="pt-4">
                  <p className="text-2xl font-bold text-blue-600">
                    {suiviData.filter(r => r['Statut'] === 'En cours').length}
                  </p>
                  <p className="text-xs text-gray-500">En cours</p>
                </CardContent>
              </Card>
            </div>

            {/* Filters */}
            <Card className="mb-4">
              <CardContent className="pt-4">
                <div className="flex flex-col md:flex-row gap-4 items-start md:items-center justify-between">
                  <div className="flex gap-2">
                    <Button variant="outline" size="sm" onClick={expandAll}>
                      <ChevronDown className="w-4 h-4 mr-1" />
                      Tout déplier
                    </Button>
                    <Button variant="outline" size="sm" onClick={collapseAll}>
                      <ChevronUp className="w-4 h-4 mr-1" />
                      Tout replier
                    </Button>
                  </div>
                  <div className="flex gap-2 items-center">
                    <Search className="w-4 h-4 text-gray-400" />
                    <Input
                      placeholder="Rechercher dépôt ou chariot..."
                      value={searchTerm}
                      onChange={(e) => setSearchTerm(e.target.value)}
                      className="w-64"
                    />
                  </div>
                </div>

                <Tabs value={activeTab} onValueChange={setActiveTab} className="mt-4">
                  <TabsList>
                    <TabsTrigger value="all">Tous</TabsTrigger>
                    <TabsTrigger value="conforme">Conforme</TabsTrigger>
                    <TabsTrigger value="constat">Constat</TabsTrigger>
                    <TabsTrigger value="encours">En cours</TabsTrigger>
                  </TabsList>
                </Tabs>
              </CardContent>
            </Card>

            {/* Depot List */}
            <div className="space-y-4">
              {filteredDepots.map((group) => (
                <Card key={group.depot} className="overflow-hidden">
                  <div 
                    className="bg-gray-100 px-4 py-3 flex items-center justify-between cursor-pointer hover:bg-gray-200 transition-colors"
                    onClick={() => toggleDepot(group.depot)}
                  >
                    <div className="flex items-center gap-3">
                      {expandedDepots.has(group.depot) ? (
                        <ChevronUp className="w-5 h-5 text-gray-500" />
                      ) : (
                        <ChevronDown className="w-5 h-5 text-gray-500" />
                      )}
                      <div>
                        <h3 className="font-semibold text-gray-900">{group.depot}</h3>
                        <p className="text-xs text-gray-500">{group.chariots.length} chariots</p>
                      </div>
                    </div>
                    <div className="flex items-center gap-4">
                      <div className="text-right">
                        <p className="text-sm font-medium">{group.averageTaux.toFixed(1)}%</p>
                        <p className="text-xs text-gray-500">Taux moyen</p>
                      </div>
                      <div className="flex gap-1">
                        {group.conformeCount > 0 && (
                          <Badge className="bg-green-500">{group.conformeCount}</Badge>
                        )}
                        {group.constatCount > 0 && (
                          <Badge className="bg-yellow-500">{group.constatCount}</Badge>
                        )}
                        {group.enCoursCount > 0 && (
                          <Badge className="bg-blue-500">{group.enCoursCount}</Badge>
                        )}
                      </div>
                      <Button 
                        variant="outline" 
                        size="sm" 
                        onClick={(e) => {
                          e.stopPropagation();
                          openExportDialog(group.depot);
                        }}
                      >
                        <Camera className="w-4 h-4 mr-1" />
                        Exporter
                      </Button>
                    </div>
                  </div>

                  {expandedDepots.has(group.depot) && (
                    <div className="border-t">
                      <div className="grid grid-cols-12 gap-2 px-4 py-2 bg-gray-50 text-xs font-medium text-gray-500">
                        <div className="col-span-2">Chariot</div>
                        <div className="col-span-3">Circuit</div>
                        <div className="col-span-2">Taux</div>
                        <div className="col-span-2">Statut</div>
                        <div className="col-span-3">Horaires</div>
                      </div>
                      <ScrollArea className="max-h-96">
                        {group.chariots.map((chariot, idx) => (
                          <div 
                            key={idx}
                            className="grid grid-cols-12 gap-2 px-4 py-3 border-t hover:bg-blue-50 cursor-pointer transition-colors"
                            onClick={() => handleChariotClick(chariot.chariotId)}
                          >
                            <div className="col-span-2 font-medium text-blue-600">
                              {chariot.chariotId}
                            </div>
                            <div className="col-span-3 text-sm text-gray-600 truncate">
                              {chariot.circuit}
                            </div>
                            <div className="col-span-2">
                              <div className="flex items-center gap-2">
                                <Progress 
                                  value={chariot.tauxExecution} 
                                  className="h-2 w-16"
                                />
                                <span className="text-xs font-medium">{chariot.tauxExecution.toFixed(0)}%</span>
                              </div>
                            </div>
                            <div className="col-span-2">
                              {getStatusBadge(chariot.statut)}
                            </div>
                            <div className="col-span-3 text-xs text-gray-500">
                              <div>{chariot.dateDebut}</div>
                              <div>{chariot.dateFin}</div>
                            </div>
                          </div>
                        ))}
                      </ScrollArea>
                    </div>
                  )}
                </Card>
              ))}
            </div>
          </>
        )}

        {suiviData.length === 0 && (
          <Card className="p-12 text-center">
            <div className="flex flex-col items-center justify-center text-gray-400">
              <Upload className="w-16 h-16 mb-4" />
              <h3 className="text-lg font-medium text-gray-900 mb-2">Aucune donnée</h3>
              <p className="text-sm">Veuillez uploader les fichiers Excel pour commencer</p>
            </div>
          </Card>
        )}
      </main>

      {/* Chariot Detail Dialog */}
      <Dialog open={dialogOpen} onOpenChange={setDialogOpen}>
        <DialogContent className="max-w-md">
          <DialogHeader>
            <DialogTitle className="flex items-center gap-2">
              <Activity className="w-5 h-5" />
              Détails du Chariot: {selectedChariot?.chariotId}
            </DialogTitle>
          </DialogHeader>
          
          {selectedChariot && (
            <div className="space-y-4">
              {selectedChariot.isStale && (
                <Alert variant="destructive">
                  <AlertTriangle className="w-4 h-4" />
                  <AlertTitle>Alerte - Données obsolètes</AlertTitle>
                  <AlertDescription>
                    Dernière mise à jour il y a {selectedChariot.minutesSinceUpdate} minutes
                    (plus de 20 minutes)
                  </AlertDescription>
                </Alert>
              )}

              <div className="grid grid-cols-2 gap-4">
                <Card>
                  <CardContent className="pt-4">
                    <div className="flex items-center gap-2 mb-2">
                      <Battery className="w-4 h-4 text-green-600" />
                      <span className="text-sm text-gray-500">Batterie</span>
                    </div>
                    <p className="text-2xl font-bold">{selectedChariot.battery}</p>
                  </CardContent>
                </Card>

                <Card>
                  <CardContent className="pt-4">
                    <div className="flex items-center gap-2 mb-2">
                      <Clock className="w-4 h-4 text-blue-600" />
                      <span className="text-sm text-gray-500">Dernière capture</span>
                    </div>
                    <p className="text-lg font-bold">{selectedChariot.lastUpdate}</p>
                    <p className="text-xs text-gray-500">
                      Il y a {selectedChariot.minutesSinceUpdate} minutes
                    </p>
                  </CardContent>
                </Card>
              </div>

              <Card>
                <CardContent className="pt-4 space-y-3">
                  <div className="flex items-center justify-between">
                    <span className="text-sm text-gray-500">Status</span>
                    <Badge 
                      className={selectedChariot.status.includes('ACTIF') ? 'bg-green-500' : 'bg-gray-500'}
                    >
                      {selectedChariot.status}
                    </Badge>
                  </div>
                  <Separator />
                  <div className="flex items-center justify-between">
                    <span className="text-sm text-gray-500">Vitesse</span>
                    <span className="font-medium">{selectedChariot.vitesse} km/h</span>
                  </div>
                  <Separator />
                  <div className="flex items-center gap-2">
                    <MapPin className="w-4 h-4 text-gray-400" />
                    <span className="text-sm text-gray-500">Position:</span>
                  </div>
                  <p className="text-sm font-mono bg-gray-100 p-2 rounded">
                    {selectedChariot.position}
                  </p>
                  <Separator />
                  <div className="flex items-center justify-between">
                    <span className="text-sm text-gray-500">IMEI</span>
                    <span className="text-xs font-mono">{selectedChariot.imei}</span>
                  </div>
                </CardContent>
              </Card>
            </div>
          )}
        </DialogContent>
      </Dialog>

      {/* Export Dialog */}
      <Dialog open={exportDialogOpen} onOpenChange={setExportDialogOpen}>
        <DialogContent className="max-w-4xl max-h-[90vh] overflow-hidden">
          <DialogHeader>
            <DialogTitle className="flex items-center justify-between">
              <span>Exporter les chariots - {currentExportDepot}</span>
            </DialogTitle>
          </DialogHeader>
          
          <div className="space-y-4">
            {/* Selection controls */}
            <div className="flex gap-2">
              <Button 
                variant="outline" 
                size="sm" 
                onClick={() => {
                  const depot = depotGroups.find(d => d.depot === currentExportDepot);
                  if (depot) selectAllInDepot(depot.chariots);
                }}
              >
                <CheckSquare className="w-4 h-4 mr-1" />
                Tout sélectionner
              </Button>
              <Button variant="outline" size="sm" onClick={deselectAll}>
                <Square className="w-4 h-4 mr-1" />
                Tout désélectionner
              </Button>
              <span className="text-sm text-gray-500 ml-auto self-center">
                {selectedForExport.size} sélectionné(s)
              </span>
            </div>

            {/* Selection list */}
            <ScrollArea className="h-48 border rounded-lg p-2">
              <div className="space-y-2">
                {depotGroups
                  .find(d => d.depot === currentExportDepot)
                  ?.chariots.map((chariot, idx) => (
                    <div 
                      key={idx}
                      className="flex items-center gap-3 p-2 hover:bg-gray-50 rounded cursor-pointer"
                      onClick={() => toggleChariotSelection(chariot.chariotId)}
                    >
                      <Checkbox 
                        checked={selectedForExport.has(chariot.chariotId)}
                        onCheckedChange={() => toggleChariotSelection(chariot.chariotId)}
                      />
                      <span className="font-medium">{chariot.chariotId}</span>
                      <span className="text-sm text-gray-500">{chariot.circuit}</span>
                      <Badge className={chariot.tauxExecution >= 80 ? 'bg-green-500' : chariot.tauxExecution >= 50 ? 'bg-yellow-500' : 'bg-red-500'}>
                        {chariot.tauxExecution.toFixed(0)}%
                      </Badge>
                    </div>
                  ))}
              </div>
            </ScrollArea>

            {/* Preview */}
            {selectedForExport.size > 0 && (
              <>
                <Separator />
                <div className="text-sm font-medium text-gray-700">Aperçu:</div>
                <ScrollArea className="h-64 border rounded-lg">
                  <div ref={exportRef} className="export-table p-4">
                    {/* Header */}
                    <div className="bg-red-500 text-white p-3 rounded-t-lg">
                      <div className="flex items-center gap-2">
                        <AlertTriangle className="w-5 h-5" />
                        <span className="font-bold">أجهزة الـ GPS ديال ديور Maarif extension</span>
                      </div>
                    </div>
                    
                    {/* Legend */}
                    <div className="flex gap-4 p-2 bg-gray-100 text-xs">
                      <div className="flex items-center gap-1">
                        <div className="w-3 h-3 rounded-full bg-green-500"></div>
                        <span>95-100%</span>
                      </div>
                      <div className="flex items-center gap-1">
                        <div className="w-3 h-3 rounded-full bg-blue-500"></div>
                        <span>90-95%</span>
                      </div>
                      <div className="flex items-center gap-1">
                        <div className="w-3 h-3 rounded-full bg-yellow-500"></div>
                        <span>80-90%</span>
                      </div>
                      <div className="flex items-center gap-1">
                        <div className="w-3 h-3 rounded-full bg-red-500"></div>
                        <span>&lt;80%</span>
                      </div>
                      <div className="flex items-center gap-1">
                        <div className="w-3 h-3 rounded-full bg-gray-500"></div>
                        <span>0%</span>
                      </div>
                    </div>

                    {/* Table */}
                    <table className="w-full border-collapse">
                      <thead>
                        <tr className="bg-blue-500 text-white">
                          <th className="p-2 text-left text-sm border">ID</th>
                          <th className="p-2 text-left text-sm border">Chariot</th>
                          <th className="p-2 text-left text-sm border">Dépôt</th>
                          <th className="p-2 text-left text-sm border">Conformité</th>
                          <th className="p-2 text-left text-sm border">Batterie</th>
                          <th className="p-2 text-left text-sm border">Mise à jour</th>
                        </tr>
                      </thead>
                      <tbody>
                        {currentDepotData.map((chariot, idx) => (
                          <tr 
                            key={idx} 
                            className={chariot.tauxExecution < 80 ? 'bg-red-100' : 'bg-white'}
                          >
                            <td className="p-2 text-sm border">{idx + 1}</td>
                            <td className="p-2 text-sm border font-medium">{chariot.chariotId}</td>
                            <td className="p-2 text-sm border">{currentExportDepot}</td>
                            <td className="p-2 text-sm border">
                              <span className={chariot.tauxExecution === 0 ? 'text-red-600 font-bold' : ''}>
                                {chariot.tauxExecution.toFixed(0)}%
                              </span>
                            </td>
                            <td className={`p-2 text-sm border font-bold ${getBatteryColor(chariot.battery)}`}>
                              {chariot.battery}
                            </td>
                            <td className="p-2 text-sm border">
                              {formatTimeAgo(chariot.minutesSinceUpdate)}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>

                    {/* Footer */}
                    <div className="p-2 bg-gray-100 text-xs text-center text-gray-500">
                      Généré: {new Date().toLocaleString('fr-FR')}
                    </div>
                  </div>
                </ScrollArea>

                <Button onClick={exportAsImage} className="w-full">
                  <Download className="w-4 h-4 mr-2" />
                  Télécharger l'image
                </Button>
              </>
            )}
          </div>
        </DialogContent>
      </Dialog>
    </div>
  );
}

export default App;
