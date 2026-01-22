
import { createClient, SupabaseClient } from '@supabase/supabase-js';
import { User, ParkingSpot, RequestPart, Vehicle, HistoryLog, ReworkSession, Role, HistoryCategory, ChatMessage, ProductionBatch, LineMessage, SyncConfig, HistoricalStationData } from '../types';
import * as XLSX from 'xlsx';

const SUPABASE_URL = 'https://uqahfzuoujqtgglsctei.supabase.co';
const SUPABASE_KEY = 'sb_publishable_NS2oWxTl5HFBkw0N4iBzLg_GRsHOb4A';

class SupabaseService {
  public supabase: SupabaseClient;

  constructor() {
    this.supabase = createClient(SUPABASE_URL, SUPABASE_KEY);
  }

  // Helper method to map database user row to User type
  private mapUser(row: any): User {
    return {
      id: row.id,
      username: row.username,
      fullName: row.full_name,
      role: row.role as Role,
      photoUrl: row.photo_url,
      password: row.password, 
      permissions: row.permissions || [],
      reworkerStatus: row.reworker_status
    };
  }

  // Authentication and user management methods
  async login(username: string, password: string): Promise<{ user: User | null, error: string | null }> {
    try {
      const { data, error } = await this.supabase.from('users').select('*').eq('username', username).eq('password', password).maybeSingle();
      if (error) return { user: null, error: error.message };
      if (!data) return { user: null, error: 'Invalid credentials' };
      return { user: this.mapUser(data), error: null };
    } catch (e: any) { return { user: null, error: e.message }; }
  }

  async register(user: Partial<User>): Promise<{ success: boolean, error: string | null }> {
    try {
      const { error } = await this.supabase.from('users').insert({
        username: user.username,
        password: user.password,
        full_name: user.fullName,
        role: user.role || 'Visitor',
        permissions: user.permissions || []
      });
      return { success: !error, error: error?.message || null };
    } catch (e: any) { return { success: false, error: e.message }; }
  }

  async getUsers(): Promise<User[]> {
    const { data } = await this.supabase.from('users').select('*').order('full_name');
    return (data || []).map(this.mapUser);
  }

  async updateUser(user: User): Promise<void> {
    await this.supabase.from('users').update({
      full_name: user.fullName,
      role: user.role,
      photo_url: user.photoUrl,
      permissions: user.permissions,
      reworker_status: user.reworkerStatus
    }).eq('id', user.id);
  }

  async updateUserStatus(username: string, status: 'ONLINE' | 'PAUSED' | 'OFFLINE'): Promise<void> {
    await this.supabase.from('users').update({ reworker_status: status }).eq('username', username);
  }

  // Chat message methods
  async getMessages(): Promise<ChatMessage[]> {
    const { data } = await this.supabase.from('chat_messages').select('*').order('timestamp', { ascending: true });
    return (data || []).map(m => ({
      id: m.id,
      userId: m.user_id,
      userName: m.user_name,
      userPhoto: m.user_photo,
      recipientId: m.recipient_id,
      text: m.text,
      timestamp: m.timestamp
    }));
  }

  async sendMessage(user: User, text: string, recipientId?: string): Promise<void> {
    await this.supabase.from('chat_messages').insert({
      user_id: user.id,
      user_name: user.fullName,
      user_photo: user.photoUrl,
      recipient_id: recipientId,
      text,
      timestamp: new Date().toISOString()
    });
  }

  // System configuration methods
  async getSyncConfig(): Promise<SyncConfig | null> {
    const { data } = await this.supabase.from('sync_configs').select('*').limit(1).maybeSingle();
    if (!data) return null;
    return {
      id: data.id,
      url: data.url,
      lastSync: data.last_sync,
      status: data.status,
      lastError: data.last_error,
      updatedBy: data.updated_by
    };
  }

  async saveSyncConfig(config: Partial<SyncConfig>): Promise<void> {
    const dbData = {
      url: config.url,
      status: config.status || 'IDLE',
      last_sync: config.lastSync,
      last_error: config.lastError,
      updated_by: config.updated_by,
      updated_at: new Date().toISOString()
    };
    const { data: existing } = await this.supabase.from('sync_configs').select('id').limit(1).maybeSingle();
    if (existing) { await this.supabase.from('sync_configs').update(dbData).eq('id', existing.id); } 
    else { await this.supabase.from('sync_configs').insert({ ...dbData, id: 'main-sync' }); }
  }

  // Vehicle management methods
  async getVehicles(): Promise<Vehicle[]> {
    const { data } = await this.supabase.from('vehicles').select('*').order('created_at', { ascending: false });
    return (data || []).map(v => ({ 
      vin: v.vin, model: v.model, color: v.color, origin: v.origin, destination: v.destination, status: v.status, 
      missingParts: v.missing_parts || [], observations: v.observations, responsible: v.responsible || [],
      createdAt: v.created_at, createdBy: v.created_by, finishedAt: v.finished_at, history: [] 
    }));
  }

  async addVehicle(v: Vehicle): Promise<void> {
    await this.supabase.from('vehicles').insert({
      vin: v.vin.trim().toUpperCase(),
      model: v.model,
      color: v.color,
      origin: v.origin,
      destination: v.destination,
      status: v.status,
      missing_parts: v.missingParts,
      observations: v.observations,
      responsible: v.responsible,
      created_at: v.createdAt,
      created_by: v.createdBy
    });
  }

  async updateVehicle(vin: string, updates: Partial<Vehicle>): Promise<void> {
    const dbData: any = {};
    if (updates.vin) dbData.vin = updates.vin;
    if (updates.model) dbData.model = updates.model;
    if (updates.color) dbData.color = updates.color;
    if (updates.origin) dbData.origin = updates.origin;
    if (updates.destination) dbData.destination = updates.destination;
    if (updates.status) dbData.status = updates.status;
    if (updates.missingParts) dbData.missing_parts = updates.missingParts;
    if (updates.observations) dbData.observations = updates.observations;
    if (updates.responsible) dbData.responsible = updates.responsible;
    if (updates.finishedAt) dbData.finished_at = updates.finishedAt;
    await this.supabase.from('vehicles').update(dbData).eq('vin', vin);
  }

  async bulkUpsertVehicles(vehicles: any[]): Promise<{ success: number, errors: number }> {
    let success = 0; let errors = 0;
    for (const v of vehicles) {
      try {
        const { error } = await this.supabase.from('vehicles').upsert({
          vin: v.vin.trim().toUpperCase(),
          model: v.model,
          color: v.color,
          origin: v.origin || 'IMPORT',
          destination: v.destination || 'IMPORT',
          status: v.status || 'OFFLINE',
          missing_parts: v.missingParts || [],
          observations: v.observations || 'Imported from Excel',
          responsible: v.responsible || [],
          created_at: v.createdAt || new Date().toISOString(),
          created_by: v.createdBy || 'SYSTEM_IMPORT'
        }, { onConflict: 'vin' });
        if (error) errors++; else success++;
      } catch (e) { errors++; }
    }
    return { success, errors };
  }

  // Parking spot and layout methods
  async getSpots(area: 'BOX_REPAIR' | 'PARKING'): Promise<ParkingSpot[]> {
    const { data } = await this.supabase.from('parking_spots').select('*').eq('area', area).order('lane').order('number');
    return (data || []).map(row => ({
      id: row.id, lane: row.lane, number: row.number, area: row.area, vin: row.vin, allocatedAt: row.allocated_at, 
      allocatedBy: row.allocated_by, shop: row.shop, waitingParts: row.waiting_parts, priority: row.priority, 
      priorityComment: row.priority_comment, reallocationReason: row.reallocation_reason, callQuality: row.call_quality, 
      missingParts: row.missing_parts || [], observations: row.observations
    }));
  }

  async updateSpot(id: string, updates: Partial<ParkingSpot>): Promise<void> {
    const dbData: any = {};
    if (updates.vin !== undefined) dbData.vin = updates.vin;
    if (updates.allocatedBy !== undefined) dbData.allocated_by = updates.allocatedBy;
    if (updates.allocatedAt !== undefined) dbData.allocated_at = updates.allocatedAt;
    if (updates.shop !== undefined) dbData.shop = updates.shop;
    // Fix: Changed updates.waiting_parts to updates.waitingParts
    if (updates.waitingParts !== undefined) dbData.waiting_parts = updates.waitingParts;
    if (updates.priority !== undefined) dbData.priority = updates.priority;
    if (updates.priorityComment !== undefined) dbData.priority_comment = updates.priorityComment;
    if (updates.reallocationReason !== undefined) dbData.reallocation_reason = updates.reallocationReason;
    if (updates.callQuality !== undefined) dbData.call_quality = updates.callQuality;
    if (updates.missingParts !== undefined) dbData.missing_parts = updates.missingParts;
    if (updates.observations !== undefined) dbData.observations = updates.observations;
    await this.supabase.from('parking_spots').update(dbData).eq('id', id);
  }

  async swapSpots(id1: string, id2: string, user: string): Promise<void> {
    const { data: s1 } = await this.supabase.from('parking_spots').select('*').eq('id', id1).single();
    if (!s1) return;
    await this.updateSpot(id2, { 
      vin: s1.vin, allocatedBy: user, allocatedAt: new Date().toISOString(), 
      shop: s1.shop, missingParts: s1.missing_parts, observations: s1.observations 
    });
    await this.updateSpot(id1, { 
      vin: null, allocatedBy: null, allocatedAt: null, shop: null, 
      missingParts: [], observations: null, callQuality: false, priority: false 
    });
  }

  async addNewLane(area: 'BOX_REPAIR' | 'PARKING', lane: string, count: number): Promise<void> {
    const spots = [];
    for (let i = 1; i <= count; i++) {
      spots.push({ id: `${area}-${lane}-${i}`, lane, number: i, area });
    }
    await this.supabase.from('parking_spots').insert(spots);
  }

  async renameLane(area: string, oldLane: string, newLane: string): Promise<void> {
    const { data: spots } = await this.supabase.from('parking_spots').select('*').eq('area', area).eq('lane', oldLane);
    if (!spots) return;
    for (const s of spots) {
      const newId = `${area}-${newLane}-${s.number}`;
      await this.supabase.from('parking_spots').update({ lane: newLane, id: newId }).eq('id', s.id);
    }
  }

  async deleteLane(area: string, lane: string): Promise<void> {
    await this.supabase.from('parking_spots').delete().eq('area', area).eq('lane', lane);
  }

  async addSpotToLane(area: string, lane: string): Promise<void> {
    const { data } = await this.supabase.from('parking_spots').select('number').eq('area', area).eq('lane', lane).order('number', { ascending: false }).limit(1).maybeSingle();
    const nextNum = (data?.number || 0) + 1;
    await this.supabase.from('parking_spots').insert({ id: `${area}-${lane}-${nextNum}`, lane, number: nextNum, area });
  }

  async removeSpotFromLane(area: string, lane: string): Promise<void> {
    const { data } = await this.supabase.from('parking_spots').select('*').eq('area', area).eq('lane', lane).order('number', { ascending: false }).limit(1).maybeSingle();
    if (!data) return;
    if (data.vin) throw new Error("Cannot remove spot with vehicle.");
    await this.supabase.from('parking_spots').delete().eq('id', data.id);
  }

  // Rework session methods
  async getReworks(): Promise<ReworkSession[]> {
    const { data } = await this.supabase.from('rework_sessions').select('*').order('start_time', { ascending: false });
    return (data || []).map(r => ({
      id: r.id, vin: r.vin, user: r.user_name, startTime: r.start_time, endTime: r.end_time, status: r.status, 
      defectsCount: r.defects_count, shop: r.shop, observations: r.observations, materials: r.materials || [], 
      notFinishedReason: r.not_finished_reason
    }));
  }

  async addRework(s: ReworkSession): Promise<ReworkSession> {
    const { data, error } = await this.supabase.from('rework_sessions').insert({
      vin: s.vin, user_name: s.user, start_time: s.startTime, status: s.status, 
      // Fix: Changed s.defects_count to s.defectsCount
      defects_count: s.defectsCount, shop: s.shop, observations: s.observations, materials: s.materials
    }).select().single();
    if (error) throw error;
    return { ...s, id: data.id };
  }

  async updateRework(id: string, updates: Partial<ReworkSession>): Promise<void> {
    const dbData: any = {};
    if (updates.status !== undefined) dbData.status = updates.status;
    if (updates.endTime !== undefined) dbData.end_time = updates.endTime;
    if (updates.observations !== undefined) dbData.observations = updates.observations;
    if (updates.defectsCount !== undefined) dbData.defects_count = updates.defectsCount;
    await this.supabase.from('rework_sessions').update(dbData).eq('id', id);
  }

  // Supply part request methods
  async getRequests(): Promise<RequestPart[]> {
    const { data } = await this.supabase.from('request_parts').select('*').order('requested_at', { ascending: false });
    return (data || []).map(r => ({
      id: r.id, vin: r.vin, line: r.line, partNumber: r.part_number, partName: r.part_name, quantity: r.quantity, 
      reason: r.reason, requester: r.requester, requestedAt: r.requested_at, approvedAt: r.approved_at, 
      processedBy: r.processed_by, lotNumber: r.lot_number, batchRetirada: r.batch_retirada, 
      caseRetirada: r.case_retirada, rejectionReason: r.rejection_reason, receivedAt: r.received_at, 
      receiverName: r.receiver_name, status: r.status, type: r.type, color: r.color
    }));
  }

  async addRequest(r: RequestPart): Promise<void> {
    await this.supabase.from('request_parts').insert({
      id: r.id, vin: r.vin, line: r.line, part_number: r.partNumber, part_name: r.partName, 
      quantity: r.quantity, reason: r.reason, requester: r.requester, requested_at: r.requestedAt, 
      status: r.status, type: r.type, color: r.color
    });
  }

  async updateRequest(id: string, updates: Partial<RequestPart>): Promise<void> {
    const dbData: any = {};
    if (updates.status !== undefined) dbData.status = updates.status;
    if (updates.processedBy !== undefined) dbData.processed_by = updates.processedBy;
    if (updates.batchRetirada !== undefined) dbData.batch_retirada = updates.batchRetirada;
    if (updates.caseRetirada !== undefined) dbData.case_retirada = updates.caseRetirada;
    if (updates.lotNumber !== undefined) dbData.lot_number = updates.lotNumber;
    if (updates.approvedAt !== undefined) dbData.approved_at = updates.approvedAt || new Date().toISOString();
    if (updates.rejectionReason !== undefined) dbData.rejection_reason = updates.rejectionReason;
    if (updates.receiverName !== undefined) dbData.receiver_name = updates.receiverName;
    if (updates.receivedAt !== undefined) dbData.received_at = updates.receivedAt;
    await this.supabase.from('request_parts').update(dbData).eq('id', id);
  }

  // Production batch and line message methods
  async getBatches(): Promise<ProductionBatch[]> {
    const { data } = await this.supabase.from('production_batches').select('*').order('created_at', { ascending: false });
    return (data || []).map(b => ({
      id: b.id, name: b.name, line: b.line, totalQty: b.total_qty, removedQty: b.removed_qty, 
      models: b.models || [], colors: b.colors || {}, createdAt: b.created_at, 
      completedAt: b.completed_at, status: b.status
    }));
  }

  async addBatch(b: ProductionBatch, user: string): Promise<void> {
    await this.supabase.from('production_batches').insert({
      id: b.id, name: b.name, line: b.line, total_qty: b.totalQty, models: b.models, 
      colors: b.colors, created_at: b.createdAt, status: b.status
    });
    await this.logHistory(b.name, 'CREATE_BATCH', user, `Created batch ${b.name}`, 'KPI');
  }

  async updateBatch(id: string, updates: Partial<ProductionBatch>): Promise<void> {
    const dbData: any = {};
    if (updates.name !== undefined) dbData.name = updates.name;
    if (updates.status !== undefined) dbData.status = updates.status;
    if (updates.colors !== undefined) {
      dbData.colors = updates.colors;
      dbData.total_qty = Object.values(updates.colors).reduce((a: any, b: any) => a + b, 0);
    }
    await this.supabase.from('production_batches').update(dbData).eq('id', id);
  }

  async decrementBatchQty(id: string, color: string): Promise<void> {
    const { data } = await this.supabase.from('production_batches').select('*').eq('id', id).single();
    if (!data) return;
    const colors = data.colors || {};
    if (colors[color] > 0) {
      colors[color] -= 1;
      await this.supabase.from('production_batches').update({ 
        colors, total_qty: data.total_qty - 1 
      }).eq('id', id);
    }
  }

  async incrementBatchQty(id: string, color: string): Promise<void> {
    const { data } = await this.supabase.from('production_batches').select('*').eq('id', id).single();
    if (!data) return;
    const colors = data.colors || {};
    colors[color] = (colors[color] || 0) + 1;
    await this.supabase.from('production_batches').update({ 
      colors, total_qty: data.total_qty + 1 
    }).eq('id', id);
  }

  async deleteBatch(id: string): Promise<void> {
    await this.supabase.from('production_batches').delete().eq('id', id);
  }

  async setLineMessage(line: string, message: string, durationMinutes: number): Promise<void> {
    const expiresAt = new Date();
    expiresAt.setMinutes(expiresAt.getMinutes() + durationMinutes);
    await this.supabase.from('line_messages').upsert({ 
      line, message, expires_at: expiresAt.toISOString() 
    }, { onConflict: 'line' });
  }

  async getLineMessages(): Promise<LineMessage[]> {
    const { data } = await this.supabase.from('line_messages').select('*');
    return (data || []).map(m => ({ line: m.line, message: m.message, expiresAt: m.expires_at }));
  }

  // History log methods
  async getHistory(): Promise<HistoryLog[]> {
    const { data } = await this.supabase.from('history_logs').select('*').order('date', { ascending: false });
    return (data || []).map(h => ({
      id: h.id, date: h.date, vin: h.vin, action: h.action, user: h.user_name, details: h.details, category: h.category
    }));
  }

  async logHistory(vin: string, action: string, user: string, details: string, category: HistoryCategory): Promise<void> {
    await this.supabase.from('history_logs').insert({ 
      vin: vin.trim().toUpperCase(), action, user_name: user, details, category, date: new Date().toISOString() 
    });
  }

  // Data export and syncing methods
  async exportData(data: any[], filename: string): Promise<void> {
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Report");
    XLSX.writeFile(wb, `${filename}_${new Date().getTime()}.xlsx`);
  }

  async bulkUpsertHistoricalData(records: HistoricalStationData[]): Promise<{ success: number; errors: number }> {
    if (records.length === 0) return { success: 0, errors: 0 };
    const dbRecords = records.map(r => ({
      row_num: r.rowNum,
      station_name: r.stationName,
      vin: r.vin.trim().toUpperCase(),
      vehicle_body_no: r.vehicleBodyNo,
      xs_model_code: r.xsModelCode,
      create_time: r.createTime,
      order_code: r.orderCode,
      car_type: r.carType,
      vehicle_model_code: r.vehicleModelCode,
      brand_name: r.brandName,
      produce_date: r.produceDate,
      color_name: r.colorName,
      car_model_name: r.carModelName,
      engine_no: r.engineNo,
      engine_model: r.engineModel,
      transmission: r.transmission,
      battery_code: r.batteryCode,
      // Fix: Changed r.state_name to r.stateName
      state_name: r.stateName
    }));

    let success = 0;
    let errors = 0;
    const batchSize = 500;
    for (let i = 0; i < dbRecords.length; i += batchSize) {
      const batch = dbRecords.slice(i, i + batchSize);
      try {
        const { error } = await this.supabase
          .from('historical_station_data')
          .upsert(batch, { onConflict: 'vin,station_name' });
        if (error) { errors += batch.length; } else { success += batch.length; }
      } catch (e) { errors += batch.length; }
    }
    return { success, errors };
  }

  async getRecentHistoricalData(limit: number = 100): Promise<HistoricalStationData[]> {
    const { data } = await this.supabase
      .from('historical_station_data')
      .select('*')
      .order('create_time', { ascending: false })
      .limit(limit);
    return (data || []).map(r => ({
      rowNum: r.row_num,
      stationName: r.station_name,
      vin: r.vin,
      vehicleBodyNo: r.vehicle_body_no,
      xsModelCode: r.xs_model_code,
      createTime: r.create_time,
      orderCode: r.order_code,
      carType: r.car_type,
      vehicleModelCode: r.vehicle_model_code,
      brandName: r.brand_name,
      produceDate: r.produce_date,
      colorName: r.color_name,
      carModelName: r.car_model_name,
      engineNo: r.engine_no,
      engineModel: r.engine_model,
      transmission: r.transmission,
      batteryCode: r.battery_code,
      stateName: r.state_name
    }));
  }

  async getHistoricalStationData(vin: string): Promise<HistoricalStationData[]> {
    const { data } = await this.supabase
      .from('historical_station_data')
      .select('*')
      .eq('vin', vin.trim().toUpperCase())
      .order('create_time', { ascending: false });
    return (data || []).map(r => ({
      rowNum: r.row_num,
      stationName: r.station_name,
      vin: r.vin,
      vehicleBodyNo: r.vehicle_body_no,
      xsModelCode: r.xs_model_code,
      createTime: r.create_time,
      orderCode: r.order_code,
      carType: r.car_type,
      vehicleModelCode: r.vehicle_model_code,
      brandName: r.brand_name,
      produceDate: r.produce_date,
      colorName: r.color_name,
      carModelName: r.car_model_name,
      engineNo: r.engine_no,
      engineModel: r.engine_model,
      transmission: r.transmission,
      batteryCode: r.battery_code,
      stateName: r.state_name
    }));
  }
}

export const db = new SupabaseService();
