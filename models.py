from datetime import date, datetime

from flask_sqlalchemy import SQLAlchemy

from personil_utils import format_elapsed_time


db = SQLAlchemy()


class User(db.Model):
    __tablename__ = "admin"

    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), nullable=False, default="admin", index=True)
    is_active = db.Column(db.Boolean, nullable=False, default=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=True, index=True)
    must_change_password = db.Column(db.Boolean, nullable=False, default=False, index=True)
    is_full_admin = db.Column(db.Boolean, nullable=False, default=False)
    admin_permissions = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow, onupdate=datetime.utcnow)

    personil = db.relationship("Personil", back_populates="accounts")
    pengajuan_sij = db.relationship(
        "PengajuanSuratIzinJalan",
        back_populates="user",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    allowed_satuan_links = db.relationship(
        "AdminAllowedSatuan",
        back_populates="user",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    status_kehadiran_inputs = db.relationship(
        "StatusKehadiran",
        back_populates="input_by",
        lazy="selectin",
        foreign_keys="StatusKehadiran.input_by_user_id",
    )
    status_khusus_inputs = db.relationship(
        "StatusKhususPersonel",
        back_populates="input_by",
        lazy="selectin",
        foreign_keys="StatusKhususPersonel.input_by_user_id",
    )
    login_history = db.relationship(
        "LoginHistory",
        back_populates="user",
        lazy="selectin",
        order_by="LoginHistory.login_at.desc()",
    )
    backup_logs = db.relationship(
        "BackupLog",
        back_populates="user",
        lazy="selectin",
        order_by="BackupLog.created_at.desc()",
    )

    def __repr__(self):
        return f"<User {self.username}>"

    @property
    def is_super_admin(self):
        return self.role == "super_admin"

    @property
    def is_operator_disminpers(self):
        return self.role == "operator_disminpers"

    @property
    def is_admin(self):
        return self.role in {"super_admin", "operator_disminpers", "admin"}

    @property
    def is_pimpinan(self):
        return self.role == "pimpinan"

    @property
    def is_user(self):
        return self.role == "user"

    @property
    def permission_set(self):
        raw_value = (self.admin_permissions or "").strip()
        if not raw_value:
            return set()
        return {item.strip() for item in raw_value.split(",") if item.strip()}


class Personil(db.Model):
    __tablename__ = "personil"

    id = db.Column(db.Integer, primary_key=True)
    nama = db.Column(db.String(120), nullable=False)
    jenis_personil = db.Column(db.String(20), nullable=False, default="militer", index=True)
    nrp = db.Column(db.String(50), unique=True, nullable=True, index=True)
    nip = db.Column(db.String(50), unique=True, nullable=True, index=True)
    jabatan = db.Column(db.String(120), nullable=False, index=True)
    satuan = db.Column(db.String(120), nullable=True, index=True)
    tanggal_masuk = db.Column(db.Date, nullable=False)
    korps = db.Column(db.String(50), nullable=True)
    kelompok_militer = db.Column(db.String(20), nullable=True)
    pangkat_militer = db.Column(db.String(80), nullable=True)
    asal_lulusan = db.Column(db.String(50), nullable=True)
    tmt_tni = db.Column(db.Date, nullable=True)
    tmt_fiktif = db.Column(db.Date, nullable=True)
    golongan_pns = db.Column(db.String(50), nullable=True)
    ruang_pns = db.Column(db.String(20), nullable=True)
    tmt_pns = db.Column(db.Date, nullable=True)
    tempat_lahir = db.Column(db.String(120), nullable=True)
    tanggal_lahir = db.Column(db.Date, nullable=True)
    jenis_kelamin = db.Column(db.String(20), nullable=True)
    suku = db.Column(db.String(120), nullable=True)
    agama = db.Column(db.String(50), nullable=True)
    status_pernikahan = db.Column(db.String(10), nullable=True, index=True)
    akomodasi = db.Column(db.String(120), nullable=True)
    alamat = db.Column(db.Text, nullable=True)
    no_hp = db.Column(db.String(30), nullable=True)
    email = db.Column(db.String(120), nullable=True)
    profesi = db.Column(db.String(160), nullable=True)
    keterangan = db.Column(db.Text, nullable=True)
    foto_filename = db.Column(db.String(255), nullable=True)
    kedudukan_dinas = db.Column(db.String(20), nullable=True)
    bko_satuan_asal = db.Column(db.String(160), nullable=True)
    bko_tanggal_mulai = db.Column(db.Date, nullable=True)
    bko_tanggal_selesai = db.Column(db.Date, nullable=True)
    bko_dasar_nomor_surat = db.Column(db.String(200), nullable=True)
    bko_keterangan = db.Column(db.Text, nullable=True)

    pendidikan_umum = db.relationship(
        "PendidikanUmum",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    pendidikan_militer = db.relationship(
        "PendidikanMiliter",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    riwayat_pendidikan = db.relationship(
        "RiwayatPendidikan",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    bahasa_asing = db.relationship(
        "BahasaAsing",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    bahasa_daerah = db.relationship(
        "BahasaDaerah",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    riwayat_pangkat = db.relationship(
        "RiwayatPangkat",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    riwayat_jabatan = db.relationship(
        "RiwayatJabatan",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    riwayat_golongan_pns = db.relationship(
        "RiwayatGolonganPns",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    status_kesehatan = db.relationship(
        "StatusKesehatan",
        back_populates="personil",
        cascade="all, delete-orphan",
        uselist=False,
        lazy="selectin",
    )
    riwayat_samapta = db.relationship(
        "RiwayatSamapta",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    riwayat_tanda_jasa = db.relationship(
        "RiwayatTandaJasa",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    pengajuan_sij = db.relationship(
        "PengajuanSuratIzinJalan",
        back_populates="personil",
        lazy="selectin",
    )
    formasi_jabatan = db.relationship(
        "MasterJabatanAktif",
        back_populates="personil_pengisi",
        uselist=False,
        lazy="selectin",
        foreign_keys="MasterJabatanAktif.personil_id",
    )
    accounts = db.relationship(
        "User",
        back_populates="personil",
        lazy="selectin",
    )
    status_kehadiran_records = db.relationship(
        "StatusKehadiran",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
        order_by="StatusKehadiran.tanggal_mulai.desc()",
    )
    penugasan_khusus_records = db.relationship(
        "PenugasanKhusus",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
        order_by="PenugasanKhusus.tanggal_mulai.desc()",
    )
    status_khusus_records = db.relationship(
        "StatusKhususPersonel",
        back_populates="personil",
        cascade="all, delete-orphan",
        lazy="selectin",
        order_by="StatusKhususPersonel.tanggal_mulai.desc()",
    )

    def __repr__(self):
        return f"<Personil {self.nama}>"

    @property
    def is_pns(self):
        return self.jenis_personil == "pns"

    @property
    def is_militer(self):
        return not self.is_pns

    @property
    def strata_militer(self):
        rank_group_map = {
            "Laksamana Pertama": "PATI",
            "Laksamana Muda": "PATI",
            "Letnan Dua": "Perwira",
            "Letnan Satu": "Perwira",
            "Kapten": "Perwira",
            "Mayor": "Perwira",
            "Letkol": "Perwira",
            "Kolonel": "Perwira",
            "Sersan Dua": "Bintara",
            "Sersan Satu": "Bintara",
            "Sersan Kepala": "Bintara",
            "Sersan Mayor": "Bintara",
            "Pelda": "Bintara",
            "Peltu": "Bintara",
            "Kelasi Dua": "Tamtama",
            "Kelasi Satu": "Tamtama",
            "Kelasi Kepala": "Tamtama",
            "Kopral Dua": "Tamtama",
            "Kopral Satu": "Tamtama",
            "Kopral Kepala": "Tamtama",
        }
        return rank_group_map.get(self.pangkat_militer or self.pangkat_aktif, self.kelompok_militer or "-")

    @property
    def show_asal_lulusan(self):
        return self.is_militer and self.strata_militer in {"Bintara", "Tamtama"}

    @property
    def identifier_label(self):
        return "NIP" if self.is_pns else "NRP"

    @property
    def primary_identifier(self):
        if self.is_pns:
            return self.nip or "-"
        return self.nrp or "-"

    @property
    def current_riwayat_pangkat(self):
        if not self.riwayat_pangkat:
            return None
        return max(
            self.riwayat_pangkat,
            key=lambda item: (item.tanggal_naik_pangkat or date.min, item.id or 0),
        )

    @property
    def current_riwayat_golongan_pns(self):
        if not self.riwayat_golongan_pns:
            return None
        return max(
            self.riwayat_golongan_pns,
            key=lambda item: (item.tanggal_mulai_golongan or date.min, item.id or 0),
        )

    @property
    def current_riwayat_jabatan(self):
        if not self.riwayat_jabatan:
            return None
        jabatan_organik_rows = [
            item for item in self.riwayat_jabatan
            if (item.jenis_riwayat or "Jabatan Organik") == "Jabatan Organik"
        ]
        if not jabatan_organik_rows:
            return None
        return max(
            jabatan_organik_rows,
            key=lambda item: (item.tanggal_mulai_jabatan or date.min, item.id or 0),
        )

    @property
    def pangkat_aktif(self):
        if self.is_pns:
            return self.golongan_pns_aktif
        if self.pangkat_militer:
            return self.pangkat_militer
        latest_rank = self.current_riwayat_pangkat
        if latest_rank and latest_rank.pangkat:
            return latest_rank.pangkat
        return self.pangkat_militer or "-"

    @property
    def golongan_pns_aktif(self):
        latest_group = self.current_riwayat_golongan_pns
        if latest_group and latest_group.golongan_lengkap:
            return latest_group.golongan_lengkap

        parts = [self.golongan_pns, self.ruang_pns]
        text = " / ".join(part.strip() for part in parts if part)
        return text or "-"

    @property
    def jabatan_aktif(self):
        if self.formasi_jabatan and self.formasi_jabatan.nama_jabatan:
            return self.formasi_jabatan.nama_jabatan
        latest_position = self.current_riwayat_jabatan
        if latest_position and latest_position.jabatan:
            return latest_position.jabatan
        return self.jabatan or "-"

    @property
    def jabatan_lengkap(self):
        latest_position = self.current_riwayat_jabatan
        if latest_position:
            return latest_position.jabatan_lengkap

        legacy_parts = [self.satuan, self.jabatan]
        legacy_text = " / ".join(part.strip() for part in legacy_parts if part)
        return legacy_text or "-"

    @property
    def usia(self):
        return self.get_usia()

    def get_usia(self, reference_date=None):
        return format_elapsed_time(self.tanggal_lahir, reference_date)

    @property
    def masa_dinas_prajurit(self):
        return self.get_masa_dinas_prajurit()

    def get_masa_dinas_prajurit(self, reference_date=None):
        start_date = self.tmt_pns or self.tmt_tni or self.tanggal_masuk
        return format_elapsed_time(start_date, reference_date)

    @property
    def masa_dinas_dalam_pangkat(self):
        return self.get_masa_dinas_dalam_pangkat()

    def get_masa_dinas_dalam_pangkat(self, reference_date=None):
        if self.is_pns:
            latest_group = self.current_riwayat_golongan_pns
            if not latest_group:
                return "-"
            return format_elapsed_time(latest_group.tanggal_mulai_golongan, reference_date)
        latest_rank = self.current_riwayat_pangkat
        if not latest_rank:
            return "-"
        return format_elapsed_time(latest_rank.tanggal_naik_pangkat, reference_date)

    @property
    def lama_jabatan(self):
        return self.get_lama_jabatan()

    def get_lama_jabatan(self, reference_date=None):
        latest_position = self.current_riwayat_jabatan
        if not latest_position:
            return "-"
        return format_elapsed_time(latest_position.tanggal_mulai_jabatan, reference_date)

    @property
    def status_kesehatan_aktif(self):
        return self.status_kesehatan

    @property
    def status_kehadiran_aktif(self):
        today = date.today()
        active_records = []
        for item in self.status_kehadiran_records or []:
            if not item.tanggal_mulai:
                continue
            if item.tanggal_mulai <= today and (not item.tanggal_selesai or item.tanggal_selesai >= today):
                active_records.append(item)
        if not active_records:
            return None
        return max(active_records, key=lambda item: (item.tanggal_mulai or date.min, item.id or 0))

    @property
    def status_khusus_aktif(self):
        today = date.today()
        active_records = []
        for item in self.status_khusus_records or []:
            if not item.tanggal_mulai:
                continue
            if item.tanggal_mulai <= today and (not item.tanggal_selesai or item.tanggal_selesai >= today):
                active_records.append(item)
        if not active_records:
            return None
        return max(active_records, key=lambda item: (item.tanggal_mulai or date.min, item.id or 0))

    @property
    def riwayat_samapta_terbaru(self):
        if not self.riwayat_samapta:
            return []
        return sorted(
            self.riwayat_samapta,
            key=lambda item: (item.tanggal_tes or date.min, item.id or 0),
            reverse=True,
        )


class PendidikanUmum(db.Model):
    __tablename__ = "pendidikan_umum"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    jenjang_pendidikan = db.Column(db.String(120), nullable=False)
    tahun_tamat = db.Column(db.Integer, nullable=True)
    urutan = db.Column(db.Integer, nullable=True)

    personil = db.relationship("Personil", back_populates="pendidikan_umum")


class PendidikanMiliter(db.Model):
    __tablename__ = "pendidikan_militer"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    tanggal_lulus = db.Column(db.Date, nullable=True)
    nama_pendidikan_militer = db.Column(db.String(160), nullable=False)
    urutan = db.Column(db.Integer, nullable=True)

    personil = db.relationship("Personil", back_populates="pendidikan_militer")


class RiwayatPendidikan(db.Model):
    __tablename__ = "riwayat_pendidikan"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    tanggal_lulus = db.Column(db.Date, nullable=True)
    nama_pendidikan = db.Column(db.String(160), nullable=False)
    urutan = db.Column(db.Integer, nullable=True)

    personil = db.relationship("Personil", back_populates="riwayat_pendidikan")


class BahasaAsing(db.Model):
    __tablename__ = "bahasa_asing"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    nama_bahasa = db.Column(db.String(80), nullable=False)
    tingkat_kemampuan = db.Column(db.String(1), nullable=False)

    personil = db.relationship("Personil", back_populates="bahasa_asing")


class BahasaDaerah(db.Model):
    __tablename__ = "bahasa_daerah"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    nama_bahasa = db.Column(db.String(80), nullable=False)
    tingkat_kemampuan = db.Column(db.String(1), nullable=False)

    personil = db.relationship("Personil", back_populates="bahasa_daerah")


class RiwayatPangkat(db.Model):
    __tablename__ = "riwayat_pangkat"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    tanggal_naik_pangkat = db.Column(db.Date, nullable=True)
    pangkat = db.Column(db.String(80), nullable=False)

    personil = db.relationship("Personil", back_populates="riwayat_pangkat")


class RiwayatGolonganPns(db.Model):
    __tablename__ = "riwayat_golongan_pns"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    tanggal_mulai_golongan = db.Column(db.Date, nullable=True)
    golongan = db.Column(db.String(50), nullable=False)
    ruang = db.Column(db.String(20), nullable=True)

    personil = db.relationship("Personil", back_populates="riwayat_golongan_pns")

    @property
    def golongan_lengkap(self):
        parts = [self.golongan, self.ruang]
        text = " / ".join(part.strip() for part in parts if part)
        return text or "-"


class RiwayatJabatan(db.Model):
    __tablename__ = "riwayat_jabatan"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    jenis_riwayat = db.Column(db.String(60), nullable=True, default="Jabatan Organik")
    tanggal_mulai_jabatan = db.Column(db.Date, nullable=True)
    tanggal_selesai = db.Column(db.Date, nullable=True)
    kotama = db.Column(db.String(160), nullable=True)
    kewasgiatan = db.Column(db.String(160), nullable=True)
    satker = db.Column(db.String(160), nullable=True)
    sub_satker = db.Column(db.String(160), nullable=True)
    jabatan = db.Column(db.String(160), nullable=False)
    keterangan = db.Column(db.Text, nullable=True)
    dasar_nomor_surat = db.Column(db.String(200), nullable=True)
    lampiran_filename = db.Column(db.String(255), nullable=True)

    personil = db.relationship("Personil", back_populates="riwayat_jabatan")

    @property
    def jabatan_lengkap(self):
        if self.jabatan and not any([self.kotama, self.kewasgiatan, self.satker, self.sub_satker]):
            return self.jabatan.strip() or "-"
        parts = [self.kotama, self.kewasgiatan, self.satker, self.sub_satker, self.jabatan]
        text = " / ".join(part.strip() for part in parts if part)
        return text or "-"

    @property
    def periode_label(self):
        if self.tanggal_mulai_jabatan and self.tanggal_selesai:
            return f"{self.tanggal_mulai_jabatan.strftime('%d-%m-%Y')} s.d. {self.tanggal_selesai.strftime('%d-%m-%Y')}"
        if self.tanggal_mulai_jabatan:
            return f"Mulai {self.tanggal_mulai_jabatan.strftime('%d-%m-%Y')}"
        if self.tanggal_selesai:
            return f"Selesai {self.tanggal_selesai.strftime('%d-%m-%Y')}"
        return "-"


class StatusKesehatan(db.Model):
    __tablename__ = "status_kesehatan"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, unique=True, index=True)
    hasil_kesehatan_filename = db.Column(db.String(255), nullable=True)
    keterangan = db.Column(db.Text, nullable=True)
    status_kesehatan = db.Column(db.String(30), nullable=True)
    updated_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow, onupdate=datetime.utcnow)

    personil = db.relationship("Personil", back_populates="status_kesehatan")


class StatusKehadiran(db.Model):
    __tablename__ = "status_kehadiran"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    jenis_status = db.Column(db.String(20), nullable=False, index=True)
    tanggal_mulai = db.Column(db.Date, nullable=False, index=True)
    tanggal_selesai = db.Column(db.Date, nullable=False, index=True)
    keterangan = db.Column(db.Text, nullable=True)
    lampiran_filename = db.Column(db.String(255), nullable=True)
    input_by_user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=False, index=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)

    personil = db.relationship("Personil", back_populates="status_kehadiran_records")
    input_by = db.relationship("User", back_populates="status_kehadiran_inputs", foreign_keys=[input_by_user_id])

    @property
    def is_active_today(self):
        today = date.today()
        return self.tanggal_mulai <= today <= self.tanggal_selesai


class PenugasanKhusus(db.Model):
    __tablename__ = "penugasan_khusus"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    jenis_penugasan = db.Column(db.String(50), nullable=False, index=True)
    tanggal_mulai = db.Column(db.Date, nullable=False, index=True)
    tanggal_selesai = db.Column(db.Date, nullable=False, index=True)
    keterangan = db.Column(db.Text, nullable=True)
    lampiran_filename = db.Column(db.String(255), nullable=True)
    input_by_user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=False, index=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)

    personil = db.relationship("Personil", back_populates="penugasan_khusus_records")
    input_by = db.relationship("User", lazy="joined", foreign_keys=[input_by_user_id])

    @property
    def is_active_today(self):
        today = date.today()
        return self.tanggal_mulai <= today <= self.tanggal_selesai


class StatusKhususPersonel(db.Model):
    __tablename__ = "status_khusus_personel"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    jenis_status = db.Column(db.String(80), nullable=False, index=True)
    tanggal_mulai = db.Column(db.Date, nullable=False, index=True)
    tanggal_selesai = db.Column(db.Date, nullable=False, index=True)
    keterangan = db.Column(db.Text, nullable=True)
    lampiran_filename = db.Column(db.String(255), nullable=True)
    input_by_user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=False, index=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, onupdate=datetime.utcnow)

    personil = db.relationship("Personil", back_populates="status_khusus_records")
    input_by = db.relationship("User", back_populates="status_khusus_inputs", foreign_keys=[input_by_user_id])

    @property
    def is_active_today(self):
        today = date.today()
        return self.tanggal_mulai <= today <= self.tanggal_selesai


class RiwayatTandaJasa(db.Model):
    __tablename__ = "riwayat_tanda_jasa"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    tanggal_tanda_jasa = db.Column(db.Date, nullable=True)
    tanda_jasa_lengkap = db.Column(db.String(200), nullable=False)

    personil = db.relationship("Personil", back_populates="riwayat_tanda_jasa")


class RiwayatSamapta(db.Model):
    __tablename__ = "riwayat_samapta"

    id = db.Column(db.Integer, primary_key=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=False, index=True)
    tanggal_tes = db.Column(db.Date, nullable=True)
    tahun_tes = db.Column(db.Integer, nullable=True)
    semester = db.Column(db.String(20), nullable=True)
    periode_tes = db.Column(db.String(120), nullable=True)
    baterai_a_lari = db.Column(db.String(50), nullable=True)
    baterai_b_pull_up = db.Column(db.String(50), nullable=True)
    baterai_b_push_up = db.Column(db.String(50), nullable=True)
    baterai_b_sit_up = db.Column(db.String(50), nullable=True)
    baterai_b_shuttle_run = db.Column(db.String(50), nullable=True)
    baterai_c_renang = db.Column(db.String(50), nullable=True)
    nilai_baterai_a = db.Column(db.String(20), nullable=True)
    nilai_pull_up = db.Column(db.String(20), nullable=True)
    nilai_push_up = db.Column(db.String(20), nullable=True)
    nilai_sit_up = db.Column(db.String(20), nullable=True)
    nilai_shuttle_run = db.Column(db.String(20), nullable=True)
    nilai_baterai_c = db.Column(db.String(20), nullable=True)
    nilai_baterai_b = db.Column(db.String(20), nullable=True)
    nilai_total_samapta = db.Column(db.String(20), nullable=True)
    keterangan = db.Column(db.Text, nullable=True)

    personil = db.relationship("Personil", back_populates="riwayat_samapta")

    @property
    def periode_label(self):
        if self.semester and self.tahun_tes:
            return f"{self.semester} {self.tahun_tes}"
        if self.periode_tes:
            return self.periode_tes
        if self.tanggal_tes:
            return self.tanggal_tes.strftime("%d-%m-%Y")
        return "-"

    @property
    def tanggal_label(self):
        if self.tanggal_tes:
            return self.tanggal_tes.strftime("%d-%m-%Y")
        return "-"


class PengajuanSuratIzinJalan(db.Model):
    __tablename__ = "pengajuan_surat_izin_jalan"

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=False, index=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=True, index=True)
    nama = db.Column(db.String(160), nullable=False)
    pangkat_nrp = db.Column(db.String(160), nullable=False)
    jabatan_kesatuan = db.Column(db.String(200), nullable=False)
    pengikut = db.Column(db.Text, nullable=True)
    pergi_dari = db.Column(db.String(120), nullable=False, default="Sorong")
    tempat_tujuan = db.Column(db.String(160), nullable=False)
    keperluan = db.Column(db.Text, nullable=False)
    kendaraan = db.Column(db.String(160), nullable=True)
    berangkat_tanggal = db.Column(db.Date, nullable=False)
    kembali_tanggal = db.Column(db.Date, nullable=False)
    catatan = db.Column(db.Text, nullable=True)
    jabatan_penandatangan = db.Column(db.String(80), nullable=False)
    nama_penandatangan = db.Column(db.String(160), nullable=False)
    buku_permohonan_filename = db.Column(db.String(255), nullable=True)
    sij_final_filename = db.Column(db.String(255), nullable=True)
    alasan_penolakan = db.Column(db.Text, nullable=True)
    nomor_surat = db.Column(db.String(120), nullable=True)
    status = db.Column(db.String(40), nullable=False, default="Diajukan", index=True)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow, onupdate=datetime.utcnow)

    user = db.relationship("User", back_populates="pengajuan_sij")
    personil = db.relationship("Personil", back_populates="pengajuan_sij")

    @property
    def pangkat_penandatangan(self):
        if self.jabatan_penandatangan == "Panglima Koarmada III":
            return "Laksamana Muda"
        return "Laksamana Pertama"

    @property
    def uses_an_panglima(self):
        return self.jabatan_penandatangan in {
            "Kepala Staf",
            "Ir Koarmada III",
            "Kapoksahli Koarmada III",
        }


class MasterKorps(db.Model):
    __tablename__ = "master_korps"
    __table_args__ = (
        db.UniqueConstraint("nama_korps", "strata_militer", name="uq_master_korps_name_strata"),
    )

    id = db.Column(db.Integer, primary_key=True)
    nama_korps = db.Column(db.String(80), nullable=False)
    strata_militer = db.Column(db.String(20), nullable=False, index=True)
    is_active = db.Column(db.Boolean, nullable=False, default=True, index=True)
    urutan = db.Column(db.Integer, nullable=True, default=0)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow, onupdate=datetime.utcnow)

    def __repr__(self):
        return f"<MasterKorps {self.nama_korps} ({self.strata_militer})>"

    @property
    def strata_label(self):
        if self.strata_militer == "Perwira":
            return "Perwira / PATI"
        return self.strata_militer


class MasterSatuan(db.Model):
    __tablename__ = "master_satuan"
    __table_args__ = (
        db.UniqueConstraint("nama_satuan", name="uq_master_satuan_name"),
    )

    id = db.Column(db.Integer, primary_key=True)
    nama_satuan = db.Column(db.String(120), nullable=False)
    is_active = db.Column(db.Boolean, nullable=False, default=True, index=True)
    urutan = db.Column(db.Integer, nullable=True, default=0)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow, onupdate=datetime.utcnow)

    def __repr__(self):
        return f"<MasterSatuan {self.nama_satuan}>"


class AdminAllowedSatuan(db.Model):
    __tablename__ = "admin_allowed_satuan"
    __table_args__ = (
        db.UniqueConstraint("user_id", "satuan_id", name="uq_admin_allowed_satuan"),
    )

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=False, index=True)
    satuan_id = db.Column(db.Integer, db.ForeignKey("master_satuan.id"), nullable=False, index=True)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)

    user = db.relationship("User", back_populates="allowed_satuan_links")
    satuan = db.relationship("MasterSatuan", lazy="joined")


class LoginHistory(db.Model):
    __tablename__ = "login_history"

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=True, index=True)
    username = db.Column(db.String(80), nullable=True, index=True)
    role = db.Column(db.String(20), nullable=True, index=True)
    status = db.Column(db.String(20), nullable=False, index=True)
    ip_address = db.Column(db.String(80), nullable=True)
    user_agent = db.Column(db.String(255), nullable=True)
    login_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, index=True)

    user = db.relationship("User", back_populates="login_history")


class BackupSetting(db.Model):
    __tablename__ = "backup_setting"

    id = db.Column(db.Integer, primary_key=True)
    server_backup_path = db.Column(db.Text, nullable=True)
    automatic_enabled = db.Column(db.Boolean, nullable=False, default=False)
    updated_by_user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=True, index=True)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow, onupdate=datetime.utcnow)

    updated_by = db.relationship("User", foreign_keys=[updated_by_user_id])


class BackupLog(db.Model):
    __tablename__ = "backup_log"

    id = db.Column(db.Integer, primary_key=True)
    jenis = db.Column(db.String(20), nullable=False, index=True)
    status = db.Column(db.String(20), nullable=False, index=True)
    filename = db.Column(db.String(255), nullable=True)
    lokasi = db.Column(db.Text, nullable=True)
    keterangan = db.Column(db.Text, nullable=True)
    error_message = db.Column(db.Text, nullable=True)
    user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=True, index=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, index=True)

    user = db.relationship("User", back_populates="backup_logs")


class AuditLog(db.Model):
    __tablename__ = "audit_log"

    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("admin.id"), nullable=True, index=True)
    username = db.Column(db.String(80), nullable=True, index=True)
    role = db.Column(db.String(20), nullable=True, index=True)
    action = db.Column(db.String(30), nullable=False, index=True)
    endpoint = db.Column(db.String(120), nullable=True, index=True)
    method = db.Column(db.String(10), nullable=True)
    path = db.Column(db.String(500), nullable=True)
    ip_address = db.Column(db.String(80), nullable=True)
    status_code = db.Column(db.Integer, nullable=True)
    detail = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow, index=True)

    user = db.relationship("User", foreign_keys=[user_id])


class MasterJabatanKorpsTarget(db.Model):
    __tablename__ = "master_jabatan_korps_target"
    __table_args__ = (
        db.UniqueConstraint("jabatan_id", "korps_value", name="uq_master_jabatan_korps_target"),
    )

    id = db.Column(db.Integer, primary_key=True)
    jabatan_id = db.Column(db.Integer, db.ForeignKey("master_jabatan_aktif.id"), nullable=False, index=True)
    korps_value = db.Column(db.String(80), nullable=False, index=True)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)

    jabatan = db.relationship("MasterJabatanAktif", back_populates="korps_target_links")


class MasterJabatanAktif(db.Model):
    __tablename__ = "master_jabatan_aktif"
    __table_args__ = (
        db.UniqueConstraint("nama_jabatan", "satuan_id", name="uq_master_jabatan_name_satuan"),
    )

    id = db.Column(db.Integer, primary_key=True)
    jenis_formasi = db.Column(db.String(20), nullable=True, index=True)
    nama_jabatan = db.Column(db.String(160), nullable=False)
    satuan_id = db.Column(db.Integer, db.ForeignKey("master_satuan.id"), nullable=False, index=True)
    personil_id = db.Column(db.Integer, db.ForeignKey("personil.id"), nullable=True, unique=True, index=True)
    strata_jabatan = db.Column(db.String(20), nullable=True, index=True)
    pangkat_target = db.Column(db.String(80), nullable=True, index=True)
    korps_target = db.Column(db.String(80), nullable=True, index=True)
    korps_target_multi = db.Column(db.Text, nullable=True)
    target_syardik = db.Column(db.String(80), nullable=True, index=True)
    golongan_target = db.Column(db.String(50), nullable=True, index=True)
    kelas_jabatan = db.Column(db.Integer, nullable=True, index=True)
    is_active = db.Column(db.Boolean, nullable=False, default=True, index=True)
    urutan = db.Column(db.Integer, nullable=True, default=0)
    keterangan = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, nullable=True, default=datetime.utcnow, onupdate=datetime.utcnow)

    satuan = db.relationship("MasterSatuan", lazy="joined")
    personil_pengisi = db.relationship(
        "Personil",
        back_populates="formasi_jabatan",
        lazy="joined",
        foreign_keys=[personil_id],
    )
    korps_target_links = db.relationship(
        "MasterJabatanKorpsTarget",
        back_populates="jabatan",
        cascade="all, delete-orphan",
        lazy="selectin",
        order_by="MasterJabatanKorpsTarget.id.asc()",
    )

    @property
    def status_formasi(self):
        return "Terisi" if self.personil_pengisi else "Kosong"

    @property
    def is_terisi(self):
        return self.personil_pengisi is not None

    @property
    def jenis_formasi_label(self):
        return self.jenis_formasi or "-"

    @property
    def korps_target_values(self):
        if self.korps_target_links:
            values = []
            for item in self.korps_target_links:
                value = (item.korps_value or "").strip()
                if value and value not in values:
                    values.append(value)
            if values:
                return values
        raw_value = (self.korps_target_multi or "").strip()
        if raw_value:
            return [item.strip() for item in raw_value.split(",") if item.strip()]
        if self.korps_target:
            return [self.korps_target.strip()]
        return []

    @property
    def korps_target_has_bs(self):
        return "BS" in self.korps_target_values

    @property
    def korps_target_display(self):
        values = self.korps_target_values
        if not values:
            return "-"
        if values == ["BS"]:
            return "BS (Bisa semua Korps)"
        return ", ".join(values)

    @property
    def target_label(self):
        def clean(value):
            if value is None:
                return ""
            text = str(value).strip()
            return "" if text.lower() in {"none", "null", "nan"} else text

        if self.jenis_formasi == "Militer":
            parts = [clean(self.strata_jabatan), clean(self.pangkat_target)]
            return " / ".join(part for part in parts if part) or "-"
        if self.jenis_formasi == "PNS":
            return clean(self.golongan_target) or "-"
        return "-"


Admin = User
