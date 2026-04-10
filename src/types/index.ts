export interface SuiviExecutionRow {
  'Planning Id': string;
  'Date Début / Heure Début': string;
  'Date Fin / Heure Fin': string;
  'Prefecture': string;
  'Arrondissement': string;
  'secteur': string;
  'Dépôt': string;
  'Chariot': string;
  'Circuit Théorique': string;
  'Taux Conformité Circuit': number;
  'Statut': string;
  'Date': string;
}

export interface ExportFlotteRow {
  'Type': string;
  'Délégataire': string;
  'Numéro de parc': string;
  'Prestation': string;
  'Prefecture': string;
  'Arrondissement': string;
  'Imei': string;
  'Dernière Position': string;
  'Date/Heure': string;
  'Status': string;
  'Batterie': string;
  'Vitesse (km/h)': number;
}

export interface ChariotData {
  chariotId: string;
  depot: string;
  tauxExecution: number;
  statut: string;
  circuit: string;
  secteur: string;
  dateDebut: string;
  dateFin: string;
}

export interface ChariotDetail {
  chariotId: string;
  battery: string;
  lastUpdate: string;
  status: string;
  position: string;
  vitesse: number;
  imei: string;
  isStale: boolean;
  minutesSinceUpdate: number;
}

export interface DepotGroup {
  depot: string;
  chariots: ChariotData[];
  averageTaux: number;
  conformeCount: number;
  constatCount: number;
  enCoursCount: number;
}
