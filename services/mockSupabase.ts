import { User, ParkingSpot, RequestPart, Vehicle, HistoryLog, ReworkSession, Role, HistoryCategory, ChatMessage, ProductionBatch } from '../types';
import * as XLSX from 'xlsx';

// Initial Data
const INITIAL_ADMIN: User = {
  id: 'admin-001',
  username: 'Admin',
  fullName: 'Admin Geral',
  role: 'Admin',
  permissions: ['ALL'], // Special keyword for super admin
  password: 'logistica@321',
  reworkerStatus: 'OFFLINE'
};

const INITIAL_REWORKERS: User[] = [
  { id: 'rw-1', username: 'RW1', fullName: 'John Doe', role: 'Reworker', permissions: ['REWORKERS'], password: '123', reworkerStatus: 'ONLINE' },
  { id: 'rw-2', username: 'RW2', fullName: 'Jane Smith', role: 'Reworker', permissions: ['REWORKERS'], password: '123', reworkerStatus: 'PAUSED' },
  { id: 'rw-3', username: 'RW3', fullName: 'Bob Wilson', role: 'Reworker', permissions: ['REWORKERS'], password: '123', reworkerStatus: 'OFFLINE' },
];

class MockSupabaseService {
  private users: User[] = [INITIAL_ADMIN, ...INITIAL_REWORKERS];
  private spots: ParkingSpot[] = [];
  private requests: RequestPart[] = [];
  private vehicles: Vehicle[] = [];
  private history: HistoryLog[] = [];
  private reworks: ReworkSession[] = [];
  private chatMessages: ChatMessage[] = [];
  private lines: string[] = ['Trim Line', 'Chassis Line', 'Final Line', 'Door Line', 'Engine Line'];
  private batches: ProductionBatch[] = [];

  constructor() {
    this.initSpots();
  }

  private initSpots() {
    // Initialize Box Repair Spots
    this.createLaneSpots('BOX_REPAIR', 'A', 10);
    this.createLaneSpots('BOX_REPAIR', 'B', 10);
    this.createLaneSpots('BOX_REPAIR', 'C', 8);
    this.createLaneSpots('BOX_REPAIR', 'D', 6);
    this.createLaneSpots('BOX_REPAIR', 'SPOT', 7);

    // Initialize Parking Spots
    ['A', 'B', 'C', 'D', 'E', 'F'].forEach(lane => {
      this.createLaneSpots('PARKING', lane, 34);
    });
  }

  private createLaneSpots(area: 'BOX_REPAIR' | 'PARKING', lane: string, count: number) {
    for (let i = 1; i <= count; i++) {
      this.spots.push({
        id: `${area}-${lane}-${i}`,
        lane,
        number: i,
        area,
        vin: null,
        allocatedAt: null,
        allocatedBy: null,
        shop: null,
        waitingParts: false,
        priority: false
      });
    }
  }

  // --- Auth ---
  login(username: string, password: string):User | null {
    const user = this.users.find(u => u.username === username && u.password === password);
    return user || null;
  }

  register(user: User): boolean {
    if (this.users.find(u => u.username === user.username)) return false;
    this.users.push({...user, reworkerStatus: 'OFFLINE'});
    this.logHistory(user.username, 'REGISTER', 'System', 'New user registered', 'USER_MANAGEMENT');
    return true;
  }

  getUsers() { return this.users; }
  
  updateUser(updatedUser: User) {
    this.users = this.users.map(u => u.id === updatedUser.id ? updatedUser : u);
    this.logHistory(updatedUser.username, 'UPDATE_USER', 'Admin', `Updated profile/permissions for ${updatedUser.fullName}`, 'USER_MANAGEMENT');
  }

  updateUserStatus(username: string, status: 'ONLINE' | 'PAUSED' | 'OFFLINE') {
    this.users = this.users.map(u => u.username === username ? { ...u, reworkerStatus: status } : u);
  }

  deleteUser(userId: string) {
    this.users = this.users.filter(u => u.id !== userId);
    this.logHistory('N/A', 'DELETE_USER', 'Admin', `User ID ${userId} deleted`, 'USER_MANAGEMENT');
  }

  changePassword(userId: string, newPass: string) {
    this.users = this.users.map(u => u.id === userId ? { ...u, password: newPass } : u);
    this.logHistory('N/A', 'CHANGE_PASS', 'Admin', `Password changed for user ID ${userId}`, 'USER_MANAGEMENT');
  }

  // --- Chat ---
  getMessages() { 
    // Auto clean 72h
    const cutoff = new Date().getTime() - (72 * 60 * 60 * 1000);
    this.chatMessages = this.chatMessages.filter(m => new Date(m.timestamp).getTime() > cutoff);
    return this.chatMessages; 
  }

  sendMessage(user: User, text: string, recipientId?: string) {
    this.chatMessages.push({
      id: Math.random().toString(36).substr(2, 9),
      userId: user.id,
      userName: user.fullName,
      userPhoto: user.photoUrl,
      recipientId,
      text,
      timestamp: new Date().toISOString()
    });
  }

  // --- Lines ---
  getLines() { return this.lines; }
  addLine(line: string) {
      if(!this.lines.includes(line)) this.lines.push(line);
  }
  removeLine(line: string) {
      this.lines = this.lines.filter(l => l !== line);
  }

  // --- Spots ---
  getSpots(area: 'BOX_REPAIR' | 'PARKING') {
    return this.spots.filter(s => s.area === area);
  }

  updateSpot(spotId: string, updates: Partial<ParkingSpot>) {
    this.spots = this.spots.map(s => s.id === spotId ? { ...s, ...updates } : s);
  }

  // Layout Management
  renameLane(area: 'BOX_REPAIR' | 'PARKING', oldLane: string, newLane: string) {
    this.spots = this.spots.map(s => {
      if (s.area === area && s.lane === oldLane) {
        const newId = `${area}-${newLane}-${s.number}`;
        return { ...s, lane: newLane, id: newId };
      }
      return s;
    });
  }

  addSpotToLane(area: 'BOX_REPAIR' | 'PARKING', lane: string) {
    const laneSpots = this.spots.filter(s => s.area === area && s.lane === lane);
    const nextNum = laneSpots.length + 1;
    this.spots.push({
      id: `${area}-${lane}-${nextNum}`,
      lane,
      number: nextNum,
      area,
      vin: null,
      allocatedAt: null,
      allocatedBy: null,
      shop: null,
      waitingParts: false,
      priority: false
    });
  }

  removeSpotFromLane(area: 'BOX_REPAIR' | 'PARKING', lane: string) {
    const laneSpots = this.spots.filter(s => s.area === area && s.lane === lane);
    if (laneSpots.length === 0) return;
    const lastSpot = laneSpots[laneSpots.length - 1];
    if (lastSpot.vin) {
      alert("Cannot remove occupied spot!");
      return;
    }
    this.spots = this.spots.filter(s => s.id !== lastSpot.id);
  }


  // --- Vehicles ---
  getVehicles() { return this.vehicles; }
  
  addVehicle(vehicle: Vehicle) {
    const vWithDate = { ...vehicle, createdAt: new Date().toISOString() };
    this.vehicles.unshift(vWithDate);
    this.logHistory(vehicle.vin, 'VEHICLE_ADDED', 'System', `Added to ${vehicle.destination}`, 'FAST_REPAIR');
  }

  updateVehicle(vin: string, updates: Partial<Vehicle>) {
    this.vehicles = this.vehicles.map(v => v.vin === vin ? { ...v, ...updates } : v);
  }

  // --- Batches (KPI) ---
  getBatches() { return this.batches; }
  
  addBatch(batch: ProductionBatch) {
      // If adding an ACTIVE batch, ensure others on same line are paused/upcoming (simplified: just add it)
      if (batch.status === 'ACTIVE') {
          this.batches = this.batches.map(b => 
              (b.line === batch.line && b.status === 'ACTIVE') 
              ? { ...b, status: 'COMPLETED', completedAt: new Date().toISOString() } // Retire old active
              : b
          );
      }
      this.batches.unshift(batch);
      this.logHistory('N/A', 'ADD_BATCH', 'Admin', `Added Batch ${batch.name} to ${batch.line}`, 'KPI');
  }

  updateBatch(id: string, updates: Partial<ProductionBatch>) {
      this.batches = this.batches.map(b => b.id === id ? { ...b, ...updates } : b);
      this.logHistory('N/A', 'UPDATE_BATCH', 'Admin', `Updated Batch ID ${id}`, 'KPI');
  }

  deleteBatch(id: string) {
      this.batches = this.batches.filter(b => b.id !== id);
      this.logHistory('N/A', 'DELETE_BATCH', 'Admin', `Deleted Batch ID ${id}`, 'KPI');
  }

  decrementBatchQty(batchId: string, color: string) {
      const batchIndex = this.batches.findIndex(b => b.id === batchId);
      if (batchIndex === -1) return;

      const batch = this.batches[batchIndex];
      
      // Check if specific color exists and has qty
      if (batch.colors[color] && batch.colors[color] > 0) {
          batch.colors[color] -= 1;
          batch.totalQty -= 1;

          // Check if finished
          if (batch.totalQty === 0) {
              batch.status = 'COMPLETED';
              batch.completedAt = new Date().toISOString();
              this.logHistory('N/A', 'BATCH_COMPLETE', 'System', `Batch ${batch.name} completed`, 'KPI');
              
              // Activate next upcoming
              const upcoming = this.batches.filter(b => b.line === batch.line && b.status === 'UPCOMING').sort((a,b) => new Date(a.createdAt).getTime() - new Date(b.createdAt).getTime());
              if(upcoming.length > 0) {
                  const nextId = upcoming[0].id;
                  this.batches = this.batches.map(b => b.id === nextId ? { ...b, status: 'ACTIVE' } : b);
                  this.logHistory('N/A', 'BATCH_START', 'System', `Auto-started Batch ${upcoming[0].name}`, 'KPI');
              }
          }
      }
      // Force update array reference for React to notice
      this.batches = [...this.batches]; 
  }

  // --- Requests ---
  getRequests() { return this.requests; }

  addRequest(req: RequestPart) {
    this.requests.unshift(req);
    this.logHistory(req.vin || 'N/A', 'PART_REQUEST', req.requester, `Requested ${req.partName} (${req.quantity})`, 'SUPPLY_PARTS');
  }

  updateRequest(id: string, updates: Partial<RequestPart>) {
    const now = new Date().toISOString();
    this.requests = this.requests.map(r => {
        if(r.id === id) {
            const updated = { ...r, ...updates };
            if (updates.status === 'APPROVED' && r.status !== 'APPROVED') {
                updated.approvedAt = now;
            }
            return updated;
        }
        return r;
    });
    
    if (updates.status) {
         this.logHistory('N/A', 'REQUEST_UPDATE', 'System', `Status changed to ${updates.status}`, 'SUPPLY_PARTS');
    }
  }

  // --- Reworks ---
  getReworks() { return this.reworks; }
  
  addRework(session: ReworkSession) {
    this.reworks.push(session);
    this.logHistory(session.vin, 'REWORK_SESSION', session.user, `Status: ${session.status}, Defects: ${session.defectsCount}`, 'REWORKERS');
  }

  updateRework(id: string, updates: Partial<ReworkSession>) {
    this.reworks = this.reworks.map(r => r.id === id ? { ...r, ...updates } : r);
  }

  // --- History ---
  getHistory() { return this.history; }

  logHistory(vin: string, action: string, user: string, details: string, category: HistoryCategory) {
    this.history.unshift({
      id: Math.random().toString(36).substr(2, 9),
      date: new Date().toISOString(),
      vin,
      action,
      user,
      details,
      category
    });
  }

  // --- Export Helper ---
  exportData(data: any[], filename: string) {
    try {
      const ws = XLSX.utils.json_to_sheet(data);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
      XLSX.writeFile(wb, `${filename}_${new Date().toISOString().split('T')[0]}.xlsx`);
    } catch (e) {
      console.error("Export failed", e);
      alert("Export failed. Please ensure environment supports xlsx.");
    }
  }
}

export const db = new MockSupabaseService();
