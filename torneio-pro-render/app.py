"""
TorneioPro - Sistema de Gestão de Torneios Escolares
Versão enxuta: app.py único + templates/base.html, manage.html, public_tournament.html + static/style.css, app.js
Execute: python app.py
"""
import os
import secrets
import random
from collections import defaultdict
from datetime import datetime, timezone
from functools import wraps
from pathlib import Path

from flask import Flask, render_template, redirect, url_for, flash, request, abort, jsonify, session, make_response
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from flask_wtf import FlaskForm
from flask_wtf.csrf import CSRFProtect
from wtforms import (StringField, PasswordField, TextAreaField, SelectField,
                     IntegerField, BooleanField, SubmitField, HiddenField,
                     FieldList, FormField, SelectMultipleField)
from wtforms.validators import (DataRequired, Length, Email, EqualTo,
                                 ValidationError, Optional, NumberRange)
from werkzeug.security import generate_password_hash, check_password_hash
from dotenv import load_dotenv

# PDF/Excel exports
from fpdf import FPDF
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from io import BytesIO

# ============================================================
# CONFIG
# ============================================================
BASE_DIR = Path(__file__).parent
load_dotenv(BASE_DIR / '.env')

# CRÍTICO: cria pasta instance/ ANTES de configurar URI do SQLite (Windows)
instance_dir = BASE_DIR / "instance"
instance_dir.mkdir(parents=True, exist_ok=True)
# Usa forward slash no URI (obrigatório no Windows)
sqlite_path = (instance_dir / "torneio.db").as_posix()

# DATABASE_URL: em produção (Render/Neon) vem via env var; local usa SQLite
database_url = os.environ.get('DATABASE_URL')
if database_url and database_url.startswith('postgres://'):
    database_url = database_url.replace('postgres://', 'postgresql://', 1)

class Config:
    SECRET_KEY = os.environ.get('SECRET_KEY') or 'dev-secret-' + secrets.token_hex(16)
    SQLALCHEMY_DATABASE_URI = database_url or f'sqlite:///{sqlite_path}'
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    WTF_CSRF_ENABLED = True
    WTF_CSRF_TIME_LIMIT = None
    SESSION_COOKIE_HTTPONLY = True
    SESSION_COOKIE_SECURE = os.environ.get('DATABASE_URL') is not None  # True em produção (HTTPS)
    SESSION_COOKIE_SAMESITE = 'Lax'
    PERMANENT_SESSION_LIFETIME = 3600
    MAX_SEEDS_PER_CATEGORY = 4

app = Flask(__name__)
app.config.from_object(Config)

# ProxyFix: necessário no Render/Railway/Fly (HTTPS termina no load balancer)
from werkzeug.middleware.proxy_fix import ProxyFix
app.wsgi_app = ProxyFix(app.wsgi_app, x_proto=1, x_host=1)

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = 'login'
login_manager.login_message = 'Faça login para acessar.'
login_manager.login_message_category = 'info'
csrf = CSRFProtect(app)

# ============================================================
# MODELS
# ============================================================
tournament_helpers = db.Table('tournament_helpers',
    db.Column('user_id', db.Integer, db.ForeignKey('user.id'), primary_key=True),
    db.Column('tournament_id', db.Integer, db.ForeignKey('tournament.id'), primary_key=True),
    db.Column('assigned_at', db.DateTime, default=lambda: datetime.now(timezone.utc))
)

class User(UserMixin, db.Model):
    __tablename__ = 'user'
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False, index=True)
    email = db.Column(db.String(120), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(256), nullable=False)
    full_name = db.Column(db.String(100), nullable=False)
    is_super_admin = db.Column(db.Boolean, default=False)
    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))
    last_login = db.Column(db.DateTime)
    password_changed_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))

    owned_tournaments = db.relationship('Tournament', back_populates='owner', lazy='dynamic', foreign_keys='Tournament.owner_id')
    helped_tournaments = db.relationship('Tournament', secondary=tournament_helpers, back_populates='helpers')
    wall_posts = db.relationship('WallPost', back_populates='author', lazy='dynamic')

    def set_password(self, pwd): self.password_hash = generate_password_hash(pwd); self.password_changed_at = datetime.now(timezone.utc)
    def check_password(self, pwd): return check_password_hash(self.password_hash, pwd)
    def generate_reset_token(self): return secrets.token_urlsafe(32)

class Tournament(db.Model):
    __tablename__ = 'tournament'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(150), nullable=False)
    description = db.Column(db.Text)
    access_code = db.Column(db.String(20), unique=True, nullable=False, index=True)
    owner_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    is_active = db.Column(db.Boolean, default=True)
    allow_guest_access = db.Column(db.Boolean, default=True)
    registration_open = db.Column(db.Boolean, default=True)    # Inscrições abertas
    is_finished = db.Column(db.Boolean, default=False)         # Campeonato encerrado
    finished_at = db.Column(db.DateTime)                       # Data/hora do encerramento
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))
    updated_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))
    brackets_generated_at = db.Column(db.DateTime)

    owner = db.relationship('User', back_populates='owned_tournaments', foreign_keys=[owner_id])
    helpers = db.relationship('User', secondary=tournament_helpers, back_populates='helped_tournaments')
    categories = db.relationship('Category', back_populates='tournament', lazy='dynamic', cascade='all, delete-orphan')
    classes = db.relationship('SchoolClass', back_populates='tournament', lazy='dynamic', cascade='all, delete-orphan')
    matches = db.relationship('Match', back_populates='tournament', lazy='dynamic')
    wall_posts = db.relationship('WallPost', back_populates='tournament', lazy='dynamic', cascade='all, delete-orphan')
    # Global (tournament-level) - viewonly, sem back_populates para evitar conflitos
    global_matches = db.relationship('Match', primaryjoin="and_(Match.tournament_id==Tournament.id, Match.category_id==None)", lazy='dynamic', viewonly=True)
    global_rankings = db.relationship('Ranking', primaryjoin="and_(Ranking.tournament_id==Tournament.id, Ranking.category_id==None)", lazy='dynamic', viewonly=True)

    @property
    def all_teams(self):
        """Todas as equipes ativas e não desclassificadas do torneio"""
        return Team.query.join(Category).filter(
            Category.tournament_id == self.id,
            Team.is_active == True,
            Team.disqualified == False
        ).all()

    @property
    def all_teams_including_disqualified(self):
        """Todas as equipes ativas, incluindo desclassificadas (para exibição admin)"""
        return Team.query.join(Category).filter(
            Category.tournament_id == self.id,
            Team.is_active == True
        ).all()

    def gen_code(self):
        chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'
        while True:
            code = ''.join(secrets.choice(chars) for _ in range(8))
            if not Tournament.query.filter_by(access_code=code).first(): return code

    def __repr__(self): return f'<Tournament {self.name}>'

class Category(db.Model):
    __tablename__ = 'category'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    description = db.Column(db.Text)
    tournament_id = db.Column(db.Integer, db.ForeignKey('tournament.id'), nullable=False, index=True)
    max_team_members = db.Column(db.Integer, default=10)      # máx integrantes por equipe
    max_teams = db.Column(db.Integer, default=0)              # 0 = sem limite, >0 = vagas fixas
    max_seeds = db.Column(db.Integer, default=4)
    is_active = db.Column(db.Boolean, default=True)
    is_custom = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))
    brackets_generated = db.Column(db.Boolean, default=False)
    brackets_generated_at = db.Column(db.DateTime)

    tournament = db.relationship('Tournament', back_populates='categories')
    teams = db.relationship('Team', back_populates='category', lazy='dynamic', cascade='all, delete-orphan')
    seeds = db.relationship('Seed', back_populates='category', lazy='dynamic', cascade='all, delete-orphan')
    matches = db.relationship('Match', back_populates='category', lazy='dynamic')
    rankings = db.relationship('Ranking', back_populates='category', lazy='dynamic', cascade='all, delete-orphan')

    PREDEFINED = [
        ('Futsal', 'Quadra'), ('Handebol', 'Quadra'), ('Vôlei', 'Quadra'),
        ('Basquete', 'Quadra'), ('Futebol 7', 'Campo'), ('Futebol 11', 'Campo'),
        ('Atletismo', 'Pista'), ('Natação', 'Piscina'), ('Xadrez', 'Mesa'),
        ('Tênis de Mesa', 'Mesa'), ('Badminton', 'Quadra'), ('Outros', 'Diversos'),
    ]

    @property
    def seed_count(self): return self.seeds.count()
    def can_add_seed(self): return self.seed_count < min(self.max_seeds, 4)

    @property
    def teams_count(self): return self.teams.filter_by(is_active=True).count()

    @property
    def has_team_limit(self): return self.max_teams and self.max_teams > 0

    @property
    def teams_remaining(self):
        if not self.has_team_limit:
            return None
        return max(0, self.max_teams - self.teams_count)

    @property
    def is_full(self):
        if not self.has_team_limit:
            return False
        return self.teams_count >= self.max_teams

    def __repr__(self): return f'<Category {self.name}>'

class SchoolClass(db.Model):
    __tablename__ = 'school_class'
    id = db.Column(db.Integer, primary_key=True)
    tournament_id = db.Column(db.Integer, db.ForeignKey('tournament.id'), nullable=True, index=True)  # NULL = global
    series_number = db.Column(db.Integer, nullable=False)  # 1, 2, 3
    letter = db.Column(db.String(2), nullable=False)       # A, B, C...
    is_custom = db.Column(db.Boolean, default=False)
    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))
    # Para turmas combinadas (junção de várias turmas)
    is_combined = db.Column(db.Boolean, default=False)
    combined_class_ids = db.Column(db.Text)  # JSON list of class IDs that compose this combined class

    tournament = db.relationship('Tournament', back_populates='classes')
    teams = db.relationship('Team', back_populates='school_class', lazy='dynamic')

    @property
    def name(self):
        series_map = {1: '1ª Série', 2: '2ª Série', 3: '3ª Série'}
        if self.is_combined and self.combined_class_ids:
            import json
            try:
                ids = json.loads(self.combined_class_ids)
                if ids:
                    classes = SchoolClass.query.filter(SchoolClass.id.in_(ids)).all()
                    return ' + '.join([c.name for c in classes])
            except:
                pass
        return f"{series_map.get(self.series_number, f'{self.series_number}ª Série')} {self.letter.upper()}"

    @property
    def series(self):
        return 'Ensino Médio'

    PREDEFINED = [
        (1, 'A'), (1, 'B'),
        (2, 'A'), (2, 'B'),
        (3, 'A'), (3, 'B'),
    ]

    @classmethod
    def get_predefined(cls): return [(f'{s}{l}', f'{s}{l}') for s, l in cls.PREDEFINED]
    def __repr__(self): return f'<SchoolClass {self.name}>'

class Team(db.Model):
    __tablename__ = 'team'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    custom_class_name = db.Column(db.String(100))
    category_id = db.Column(db.Integer, db.ForeignKey('category.id'), nullable=False, index=True)
    school_class_id = db.Column(db.Integer, db.ForeignKey('school_class.id'), index=True)
    is_seed = db.Column(db.Boolean, default=False)
    seed_position = db.Column(db.Integer)
    is_active = db.Column(db.Boolean, default=True)
    disqualified = db.Column(db.Boolean, default=False)  # Equipe desclassificada
    disqualified_reason = db.Column(db.Text)              # Motivo da desclassificação
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))
    updated_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))
    registration_reset_at = db.Column(db.DateTime)
    # Para inscrição pública (guest)
    guest_email = db.Column(db.String(120))
    guest_token = db.Column(db.String(64), unique=True, index=True)

    category = db.relationship('Category', back_populates='teams')
    school_class = db.relationship('SchoolClass', back_populates='teams')
    members = db.relationship('TeamMember', back_populates='team', lazy='dynamic', cascade='all, delete-orphan', order_by='TeamMember.created_at')
    rankings = db.relationship('Ranking', back_populates='team', lazy='dynamic', cascade='all, delete-orphan')
    seed_info = db.relationship('Seed', back_populates='team', uselist=False)
    matches1 = db.relationship('Match', foreign_keys='Match.team1_id', back_populates='team1', lazy='dynamic')
    matches2 = db.relationship('Match', foreign_keys='Match.team2_id', back_populates='team2', lazy='dynamic')

    @property
    def member_count(self): return self.members.count()
    @property
    def max_allowed(self): return self.category.max_team_members if self.category else 10

    def get_display_class(self):
        if self.custom_class_name: return self.custom_class_name
        if self.school_class: return self.school_class.name
        return ''

    def reset_registration(self, by_uid):
        TeamMember.query.filter_by(team_id=self.id).delete()
        Ranking.query.filter_by(team_id=self.id).delete()
        MatchScore.query.filter_by(team_id=self.id).delete()
        self.registration_reset_at = datetime.now(timezone.utc)
        self.updated_at = datetime.now(timezone.utc)
        db.session.commit()

    def __repr__(self): return f'<Team {self.name}>'

def check_team_conflict(tournament_id, category_id, school_class_id, exclude_team_id=None):
    """Verifica se já existe equipe na mesma modalidade + série/turma."""
    if not school_class_id:
        return None
    q = Team.query.filter_by(category_id=category_id, school_class_id=school_class_id, is_active=True)
    if exclude_team_id:
        q = q.filter(Team.id != exclude_team_id)
    return q.first()

class TeamMember(db.Model):
    __tablename__ = 'team_member'
    id = db.Column(db.Integer, primary_key=True)
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=False, index=True)
    name = db.Column(db.String(100), nullable=False)
    role = db.Column(db.String(20), default='Jogador')
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))

    team = db.relationship('Team', back_populates='members')

class Seed(db.Model):
    __tablename__ = 'seed'
    id = db.Column(db.Integer, primary_key=True)
    tournament_id = db.Column(db.Integer, db.ForeignKey('tournament.id'), nullable=False, index=True)
    category_id = db.Column(db.Integer, db.ForeignKey('category.id'), nullable=True, index=True)  # NULL = global (tournament-level)
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=True, unique=True)  # nullable para seeds por série/turma sem time ainda
    school_class_id = db.Column(db.Integer, db.ForeignKey('school_class.id'), nullable=True, index=True)  # Série/turma líder do bloco
    position = db.Column(db.Integer, nullable=False)  # 1, 2, 3, 4 (posição no bracket global)
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))

    team = db.relationship('Team', back_populates='seed_info')
    category = db.relationship('Category', back_populates='seeds')
    school_class = db.relationship('SchoolClass')

    def __repr__(self): return f'<Seed Tourn:{self.tournament_id} Cat:{self.category_id} Team:{self.team_id} Class:{self.school_class_id} Pos:{self.position}>'

class Match(db.Model):
    __tablename__ = 'match'
    id = db.Column(db.Integer, primary_key=True)
    tournament_id = db.Column(db.Integer, db.ForeignKey('tournament.id'), nullable=False, index=True)
    category_id = db.Column(db.Integer, db.ForeignKey('category.id'), nullable=True, index=True)  # NULL = global bracket
    round_number = db.Column(db.Integer, nullable=False)
    match_number = db.Column(db.Integer, nullable=False)
    team1_id = db.Column(db.Integer, db.ForeignKey('team.id'), index=True)
    team2_id = db.Column(db.Integer, db.ForeignKey('team.id'), index=True)
    winner_id = db.Column(db.Integer, db.ForeignKey('team.id'), index=True)
    is_finished = db.Column(db.Boolean, default=False)
    is_bye = db.Column(db.Boolean, default=False)
    scheduled_at = db.Column(db.DateTime)
    finished_at = db.Column(db.DateTime)
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))
    updated_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))

    tournament = db.relationship('Tournament', back_populates='matches')
    category = db.relationship('Category', back_populates='matches')
    team1 = db.relationship('Team', foreign_keys=[team1_id], back_populates='matches1')
    team2 = db.relationship('Team', foreign_keys=[team2_id], back_populates='matches2')
    winner = db.relationship('Team', foreign_keys=[winner_id])
    scores = db.relationship('MatchScore', back_populates='match', lazy='dynamic', cascade='all, delete-orphan')

    def get_score(self, tid):
        s = self.scores.filter_by(team_id=tid).first()
        return s.score if s else 0

    def set_score(self, team_id, score, by_uid):
        s = self.scores.filter_by(team_id=team_id).first()
        if s:
            s.score = score
            s.updated_by = by_uid
            s.updated_at = datetime.now(timezone.utc)
        else:
            s = MatchScore(match_id=self.id, team_id=team_id, score=score, updated_by=by_uid)
            db.session.add(s)
        db.session.commit()

    def __repr__(self): return f'<Match R{self.round_number}M{self.match_number}>'

class MatchScore(db.Model):
    __tablename__ = 'match_score'
    id = db.Column(db.Integer, primary_key=True)
    match_id = db.Column(db.Integer, db.ForeignKey('match.id'), nullable=False, index=True)
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=False, index=True)
    score = db.Column(db.Integer, default=0)
    updated_by = db.Column(db.Integer, db.ForeignKey('user.id'))
    updated_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))

    match = db.relationship('Match', back_populates='scores')

class Ranking(db.Model):
    __tablename__ = 'ranking'
    id = db.Column(db.Integer, primary_key=True)
    tournament_id = db.Column(db.Integer, db.ForeignKey('tournament.id'), nullable=False, index=True)
    category_id = db.Column(db.Integer, db.ForeignKey('category.id'), nullable=True, index=True)  # NULL = global ranking
    team_id = db.Column(db.Integer, db.ForeignKey('team.id'), nullable=False, index=True)
    points = db.Column(db.Integer, default=0)
    wins = db.Column(db.Integer, default=0)
    draws = db.Column(db.Integer, default=0)
    losses = db.Column(db.Integer, default=0)
    goals_for = db.Column(db.Integer, default=0)
    goals_against = db.Column(db.Integer, default=0)
    goal_difference = db.Column(db.Integer, default=0)
    matches_played = db.Column(db.Integer, default=0)
    position = db.Column(db.Integer)
    is_manual = db.Column(db.Boolean, default=False)
    updated_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc), onupdate=lambda: datetime.now(timezone.utc))
    updated_by = db.Column(db.Integer, db.ForeignKey('user.id'))

    team = db.relationship('Team', back_populates='rankings')
    category = db.relationship('Category', back_populates='rankings')
    updater = db.relationship('User', foreign_keys=[updated_by])

    @property
    def goal_diff(self): return self.goals_for - self.goals_against

    def recalc(self):
        ms = Match.query.filter(Match.category_id==self.category_id, Match.is_finished==True,
                               ((Match.team1_id==self.team_id)|(Match.team2_id==self.team_id))).all()
        self.points = self.wins = self.draws = self.losses = self.goals_for = self.goals_against = self.matches_played = 0
        for m in ms:
            if m.winner_id:
                if m.winner_id == self.team_id:
                    self.wins += 1; self.points += 3
                else:
                    self.losses += 1
            else:
                self.draws += 1; self.points += 1
            self.matches_played += 1
            self.goals_for += m.get_score(self.team_id)
            opp_id = m.team1_id + m.team2_id - self.team_id if m.team1_id and m.team2_id else 0
            self.goals_against += m.get_score(opp_id)
        self.goal_difference = self.goals_for - self.goals_against
        db.session.commit()

    def __repr__(self): return f'<Ranking Team:{self.team_id} Pos:{self.position} Pts:{self.points}>'

class WallPost(db.Model):
    __tablename__ = 'wall_post'
    id = db.Column(db.Integer, primary_key=True)
    tournament_id = db.Column(db.Integer, db.ForeignKey('tournament.id'), nullable=False, index=True)
    author_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    title = db.Column(db.String(200))
    content = db.Column(db.Text, nullable=False)
    is_announcement = db.Column(db.Boolean, default=False)
    is_public = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))

    tournament = db.relationship('Tournament', back_populates='wall_posts')
    author = db.relationship('User', back_populates='wall_posts')

    def __repr__(self): return f'<WallPost {self.title or "sem título"}>'

# ============================================================
# FLASH MESSAGES
# ============================================================
class FM:
    TEAM_LIMIT = 'Limite de {max} integrantes por equipe atingido.'
    SEED_LIMIT = 'Máximo {max} cabeças de chave por categoria.'
    BRACKETS_CLEAR = '⚠️ Isso limpará as chaves geradas desta categoria. Confirmar?'
    TEAM_RESET = '⚠️ Remove integrantes, zera stats e limpa chaves se houver. Confirmar?'
    CAT_DELETE = '⚠️ Exclui TUDO da categoria (equipes, chaves, rankings). Irreversível. Confirmar?'
    INVALID_CODE = 'Código inválido ou torneio inativo.'
    PERM_DENIED = 'Sem permissão.'
    PWD_CHANGED = 'Senha alterada!'

def confirm(form): return form.get('confirm') == 'true'

# ============================================================
# DECORATORS (must be before routes that use them)
# ============================================================
def owner_or_helper(f):
    @wraps(f)
    def wrapper(*a, **kw):
        tid = kw.pop('tournament_id', None)
        tournament = Tournament.query.get_or_404(tid)
        if tournament.owner_id == current_user.id or current_user.is_super_admin or current_user in tournament.helpers:
            return f(tournament, *a, **kw)
        abort(403)
    return wrapper

def owner_only(f):
    @wraps(f)
    def wrapper(*a, **kw):
        tid = kw.pop('tournament_id', None)
        tournament = Tournament.query.get_or_404(tid)
        if tournament.owner_id == current_user.id or current_user.is_super_admin:
            return f(tournament, *a, **kw)
        abort(403)
    return wrapper

# ============================================================
# LOGIN MANAGER
# ============================================================
@login_manager.user_loader
def load_user(uid): return User.query.get(int(uid))

# ============================================================
# CONTEXT PROCESSORS
# ============================================================
@app.context_processor
def inject(): return {'now': datetime.now(timezone.utc), 'app_name': 'TorneioPro', 'FM': FM}

# ============================================================
# FORMS (must be before routes that use them)
# ============================================================
class LoginForm(FlaskForm):
    ident = StringField('Usuário ou Email', validators=[DataRequired()])
    password = PasswordField('Senha', validators=[DataRequired()])
    remember = BooleanField('Lembrar')
    submit = SubmitField('Entrar')

class RegisterForm(FlaskForm):
    username = StringField('Usuário', validators=[DataRequired(), Length(3,50)])
    email = StringField('Email', validators=[DataRequired(), Email()])
    full_name = StringField('Nome Completo', validators=[DataRequired(), Length(3,100)])
    password = PasswordField('Senha', validators=[DataRequired(), Length(6,100)])
    confirm = PasswordField('Confirmar', validators=[DataRequired(), EqualTo('password')])
    submit = SubmitField('Cadastrar')

class ChangePasswordForm(FlaskForm):
    current_password = PasswordField('Senha Atual', validators=[DataRequired()])
    new_password = PasswordField('Nova Senha', validators=[DataRequired(), Length(6,100)])
    confirm = PasswordField('Confirmar', validators=[DataRequired(), EqualTo('new_password')])
    submit = SubmitField('Alterar')

class ResetPasswordForm(FlaskForm):
    ident = StringField('Usuário ou Email', validators=[DataRequired()])
    submit = SubmitField('Enviar')

class TournamentForm(FlaskForm):
    name = StringField('Nome', validators=[DataRequired(), Length(3,150)])
    description = TextAreaField('Descrição', validators=[Optional(), Length(max=2000)])
    allow_guest = BooleanField('Acesso público (convidados)', default=True)
    submit = SubmitField('Salvar')

class CategoryForm(FlaskForm):
    name = StringField('Nome', validators=[DataRequired(), Length(3,100)])
    description = TextAreaField('Descrição', validators=[Optional(), Length(max=1000)])
    max_members = IntegerField('Máx. integrantes/equipe', validators=[DataRequired(), NumberRange(1,50)], default=10)
    max_teams = IntegerField('Máx. equipes (vagas) - 0 = sem limite', validators=[Optional(), NumberRange(0,64)], default=0)
    max_seeds = IntegerField('Máx. cabeças de chave', validators=[DataRequired(), NumberRange(1,4)], default=4)
    submit = SubmitField('Salvar')

class SchoolClassForm(FlaskForm):
    series_number = SelectField('Série', validators=[DataRequired()], coerce=int, choices=[
        (1, '1ª Série'), (2, '2ª Série'), (3, '3ª Série')
    ])
    letter = StringField('Turma/Letra', validators=[DataRequired(), Length(1,2)])
    submit = SubmitField('Adicionar')

class TeamForm(FlaskForm):
    name = StringField('Equipe', validators=[DataRequired(), Length(3,100)])
    class_id = SelectField('Turma/Série', validators=[DataRequired()], coerce=int, choices=[])
    custom_class = StringField('Nome personalizado da turma (opcional)', validators=[Optional(), Length(max=100)])
    submit = SubmitField('Salvar')

class MemberForm(FlaskForm):
    name = StringField('Nome', validators=[DataRequired(), Length(2,100)])
    role = SelectField('Função', choices=[('Jogador','Jogador'),('Capitão','Capitão'),('Técnico','Técnico'),('Auxiliar','Auxiliar')], default='Jogador')
    submit = SubmitField('Adicionar')

class SeedForm(FlaskForm):
    team_id = SelectField('Equipe', validators=[DataRequired()], coerce=int, choices=[])
    position = SelectField('Posição', validators=[DataRequired()], coerce=int, choices=[(1,'1ª'),(2,'2ª'),(3,'3ª'),(4,'4ª')])
    submit = SubmitField('Definir')

class MatchScoreForm(FlaskForm):
    score1 = IntegerField('Placar Time 1', validators=[Optional(), NumberRange(0,999)])
    score2 = IntegerField('Placar Time 2', validators=[Optional(), NumberRange(0,999)])
    submit = SubmitField('Atualizar')

class RankingForm(FlaskForm):
    points = IntegerField('Pontos', validators=[Optional(), NumberRange(min=0)])
    wins = IntegerField('Vitórias', validators=[Optional(), NumberRange(min=0)])
    draws = IntegerField('Empates', validators=[Optional(), NumberRange(min=0)])
    losses = IntegerField('Derrotas', validators=[Optional(), NumberRange(min=0)])
    gf = IntegerField('Gols Pró', validators=[Optional(), NumberRange(min=0)])
    ga = IntegerField('Gols Contra', validators=[Optional(), NumberRange(min=0)])
    submit = SubmitField('Atualizar')

class WallPostForm(FlaskForm):
    title = StringField('Título', validators=[Optional(), Length(max=200)])
    content = TextAreaField('Conteúdo', validators=[DataRequired(), Length(max=5000)])
    is_ann = BooleanField('Fixar como comunicado')
    is_pub = BooleanField('Público para convidados', default=True)
    submit = SubmitField('Publicar')

class GuestEnterForm(FlaskForm):
    code = StringField('Código de Acesso', validators=[DataRequired(), Length(6,20)])
    submit = SubmitField('Entrar')

# ============================================================
# ROUTES - AUTH
# ============================================================
@app.route('/')
def index():
    if current_user.is_authenticated: return redirect(url_for('dashboard'))
    return render_template('base.html', page='index')

@app.route('/login', methods=['GET','POST'])
def login():
    if current_user.is_authenticated: return redirect(url_for('dashboard'))
    form = LoginForm()
    if form.validate_on_submit():
        u = User.query.filter((User.username==form.ident.data)|(User.email==form.ident.data)).first()
        if u and u.check_password(form.password.data) and u.is_active:
            login_user(u, remember=form.remember.data)
            u.last_login = datetime.now(timezone.utc)
            db.session.commit()
            return redirect(request.args.get('next') or url_for('dashboard'))
        flash('Credenciais inválidas.', 'danger')
    return render_template('base.html', page='login', form=form)

@app.route('/logout', methods=['GET','POST'])
@login_required
def logout():
    logout_user()
    return redirect(url_for('index'))

@app.route('/register', methods=['GET','POST'])
def register():
    if current_user.is_authenticated: return redirect(url_for('dashboard'))
    form = RegisterForm()
    if form.validate_on_submit():
        if User.query.filter((User.username==form.username.data)|(User.email==form.email.data)).first():
            flash('Usuário ou email já existe.', 'danger')
        else:
            u = User(username=form.username.data, email=form.email.data, full_name=form.full_name.data)
            u.set_password(form.password.data)
            db.session.add(u); db.session.commit()
            flash('Conta criada! Faça login.', 'success')
            return redirect(url_for('login'))
    return render_template('base.html', page='register', form=form)

@app.route('/change-password', methods=['GET','POST'])
@login_required
def change_password():
    form = ChangePasswordForm()
    if form.validate_on_submit():
        if not current_user.check_password(form.current_password.data):
            flash('Senha atual incorreta.', 'danger')
        else:
            current_user.set_password(form.new_password.data)
            db.session.commit()
            flash(FM.PWD_CHANGED, 'success')
            return redirect(url_for('dashboard'))
    return render_template('base.html', page='change_pwd', form=form)

@app.route('/reset-password', methods=['GET','POST'])
def reset_password():
    form = ResetPasswordForm()
    if form.validate_on_submit():
        u = User.query.filter((User.username==form.ident.data)|(User.email==form.ident.data)).first()
        if u:
            token = u.generate_reset_token()
            flash(f'Token (simulação): {token}', 'info')
        else:
            flash('Se existir, instruções foram enviadas.', 'info')
    return render_template('base.html', page='reset_pwd', form=form)

# ============================================================
# ROUTES - DASHBOARD & TOURNAMENTS
# ============================================================
@app.route('/dashboard')
@login_required
def dashboard():
    owned = Tournament.query.filter_by(owner_id=current_user.id).order_by(Tournament.created_at.desc()).all()
    helped = Tournament.query.join(tournament_helpers).filter(tournament_helpers.c.user_id == current_user.id).order_by(Tournament.created_at.desc()).all()
    return render_template('base.html', page='dashboard', owned=owned, helped=helped)

@app.route('/tournament/create', methods=['GET','POST'])
@login_required
def create_tournament():
    form = TournamentForm()
    if form.validate_on_submit():
        t = Tournament(name=form.name.data, description=form.description.data,
                       allow_guest_access=form.allow_guest.data, owner_id=current_user.id)
        t.access_code = t.gen_code()
        db.session.add(t); db.session.commit()
        # Cria turmas padrão vinculadas ao torneio (série 1,2,3 + letras A,B)
        for s, l in SchoolClass.PREDEFINED:
            db.session.add(SchoolClass(series_number=s, letter=l, tournament_id=t.id, is_custom=False))
        for n,cat_type in Category.PREDEFINED:
            db.session.add(Category(name=n, description=f'Modalidade: {cat_type}', tournament_id=t.id, is_custom=False, max_team_members=10, max_seeds=4))
        db.session.commit()
        flash(f'Torneio criado! Código: {t.access_code}', 'success')
        return redirect(url_for('manage_tournament', tournament_id=t.id))
    return render_template('base.html', page='tournament_form', form=form, tournament=None)

def _manage_ctx(tournament, active_tab, **extra):
    """Contexto completo para manage.html"""
    cats = tournament.categories.filter_by(is_active=True).all()
    classes = tournament.classes.filter_by(is_active=True).all()
    posts = tournament.wall_posts.order_by(WallPost.is_announcement.desc(), WallPost.created_at.desc()).limit(10).all()
    total_teams = sum(c.teams.filter_by(is_active=True).count() for c in cats)
    teams_by_cat = {c.id: c.teams.filter_by(is_active=True).all() for c in cats}
    cat_form = CategoryForm()
    class_form = SchoolClassForm()
    wall_form = WallPostForm()
    ctx = dict(
        FM=FM, Category=Category, Team=Team, SchoolClass=SchoolClass, Ranking=Ranking,
        tournament=tournament, categories=cats, classes=classes, posts=posts,
        teams_by_cat=teams_by_cat, cat_form=cat_form, class_form=class_form,
        wall_form=wall_form, active_tab=active_tab, total_teams=total_teams
    )
    ctx.update(extra)
    return ctx

@app.route('/tournament/<int:tournament_id>')
@login_required
@owner_or_helper
def manage_tournament(tournament):
    return render_template('manage.html', **_manage_ctx(tournament, request.args.get('tab','overview')))

@app.route('/tournament/<int:tournament_id>/edit', methods=['GET','POST'])
@login_required
@owner_only
def edit_tournament(tournament):
    form = TournamentForm(obj=tournament)
    if form.validate_on_submit():
        tournament.name = form.name.data
        tournament.description = form.description.data
        tournament.allow_guest_access = form.allow_guest.data
        tournament.updated_at = datetime.now(timezone.utc)
        db.session.commit()
        flash('Atualizado.', 'success')
        return redirect(url_for('manage_tournament', tournament_id=tournament.id))
    return render_template('base.html', page='tournament_form', form=form, tournament=tournament)

@app.route('/tournament/<int:tournament_id>/delete', methods=['POST'])
@login_required
@owner_only
def delete_tournament(tournament):
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('manage_tournament', tournament_id=tournament.id))
    db.session.delete(tournament); db.session.commit()
    flash('Excluído.', 'success')
    return redirect(url_for('dashboard'))

# ============================================================
# CATEGORIES
# ============================================================
@app.route('/tournament/<int:tournament_id>/categories', methods=['GET','POST'])
@login_required
@owner_or_helper
def categories(tournament):
    form = CategoryForm()
    if form.validate_on_submit():
        c = Category(name=form.name.data, description=form.description.data,
                     max_team_members=form.max_members.data,
                     max_teams=form.max_teams.data,
                     max_seeds=form.max_seeds.data,
                     tournament_id=tournament.id, is_custom=True)
        db.session.add(c); db.session.commit()
        flash('Categoria adicionada.', 'success')
        return redirect(url_for('categories', tournament_id=tournament.id))
    cats = tournament.categories.filter_by(is_active=True).all()
    return render_template('manage.html', **_manage_ctx(tournament, 'categories', cat_form=form, categories=cats))

@app.route('/tournament/<int:tournament_id>/category/<int:cat_id>/edit', methods=['POST'])
@login_required
@owner_or_helper
def edit_category(tournament, cat_id):
    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)
    form = CategoryForm()
    if form.validate_on_submit():
        cat.name = form.name.data
        cat.description = form.description.data
        cat.max_team_members = form.max_members.data
        cat.max_teams = form.max_teams.data
        cat.max_seeds = form.max_seeds.data
        db.session.commit()
        flash('Atualizada.', 'success')
    return redirect(url_for('categories', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/category/<int:cat_id>/delete', methods=['POST'])
@login_required
@owner_or_helper
def delete_category(tournament, cat_id):
    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('categories', tournament_id=tournament.id))
    db.session.delete(cat); db.session.commit()
    # Atualiza ranking global após excluir categoria
    recalc_global_ranking(tournament)
    flash('Excluída.', 'success')
    return redirect(url_for('categories', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/categories/add_defaults', methods=['POST'])
@login_required
@owner_or_helper
def add_default_categories(tournament):
    for n,cat_type in Category.PREDEFINED:
        if not Category.query.filter_by(tournament_id=tournament.id, name=n).first():
            db.session.add(Category(name=n, description=f'Modalidade: {cat_type}', tournament_id=tournament.id, is_custom=False, max_team_members=10, max_teams=0, max_seeds=4))
    db.session.commit()
    flash('Modalidades padrão adicionadas.', 'success')
    return redirect(url_for('categories', tournament_id=tournament.id))

# ============================================================
# CLASSES / SÉRIES
# ============================================================
@app.route('/tournament/<int:tournament_id>/classes', methods=['GET','POST'])
@login_required
@owner_or_helper
def classes(tournament):
    form = SchoolClassForm()
    if form.validate_on_submit():
        sc = SchoolClass(
            tournament_id=tournament.id,
            series_number=form.series_number.data,
            letter=form.letter.data.upper(),
            is_custom=True
        )
        db.session.add(sc); db.session.commit()
        flash('Adicionada.', 'success')
        return redirect(url_for('classes', tournament_id=tournament.id))
    cl = tournament.classes.filter_by(is_active=True).all()
    return render_template('manage.html', **_manage_ctx(tournament, 'classes', class_form=form, classes=cl))

@app.route('/tournament/<int:tournament_id>/class/<int:cid>/delete', methods=['POST'])
@login_required
@owner_or_helper
def delete_class(tournament, cid):
    sc = SchoolClass.query.get_or_404(cid)
    if sc.tournament_id != tournament.id: abort(403)
    if sc.teams.filter_by(is_active=True).count() > 0:
        flash('Não pode excluir: tem equipes cadastradas.', 'danger')
        return redirect(url_for('classes', tournament_id=tournament.id))
    db.session.delete(sc); db.session.commit()
    flash('Removida.', 'success')
    return redirect(url_for('classes', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/classes/add_defaults', methods=['POST'])
@login_required
@owner_or_helper
def add_default_classes(tournament):
    for series_num, letter in SchoolClass.PREDEFINED:
        if not SchoolClass.query.filter_by(tournament_id=tournament.id, series_number=series_num, letter=letter).first():
            db.session.add(SchoolClass(tournament_id=tournament.id, series_number=series_num, letter=letter, is_custom=False))
    db.session.commit()
    flash('Padrões adicionados.', 'success')
    return redirect(url_for('classes', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/class/combined', methods=['POST'])
@login_required
@owner_or_helper
def create_combined_class(tournament):
    """Cria uma turma virtual combinada a partir de múltiplas turmas existentes."""
    combined_name = request.form.get('combined_name', '').strip()
    class_ids = request.form.getlist('class_ids')

    if not combined_name or len(class_ids) < 2:
        flash('Informe um nome e selecione pelo menos 2 turmas.', 'danger')
        return redirect(url_for('classes', tournament_id=tournament.id))

    # Verifica se todas as turmas pertencem ao torneio e não são combinadas
    classes = SchoolClass.query.filter(SchoolClass.id.in_(class_ids)).all()
    if len(classes) != len(class_ids):
        flash('Uma ou mais turmas não foram encontradas.', 'danger')
        return redirect(url_for('classes', tournament_id=tournament.id))

    for c in classes:
        if c.tournament_id != tournament.id:
            flash('Turma de outro torneio.', 'danger')
            return redirect(url_for('classes', tournament_id=tournament.id))
        if c.is_combined:
            flash('Não pode combinar uma turma que já é combinada.', 'danger')
            return redirect(url_for('classes', tournament_id=tournament.id))

    # Determina a série principal (usa a primeira)
    main_series = classes[0].series_number

    import json
    combined_sc = SchoolClass(
        tournament_id=tournament.id,
        series_number=main_series,
        letter='COMB',  # Letra especial para indicar combinada
        is_custom=True,
        is_combined=True,
        combined_class_ids=json.dumps([c.id for c in classes])
    )
    db.session.add(combined_sc)
    db.session.commit()
    flash(f'Turma combinada "{combined_name}" criada com {len(classes)} turmas.', 'success')
    return redirect(url_for('classes', tournament_id=tournament.id))

# ============================================================
# TEAMS & MEMBERS
# ============================================================
@app.route('/tournament/<int:tournament_id>/teams')
@login_required
@owner_or_helper
def teams(tournament):
    cats = tournament.categories.filter_by(is_active=True).all()
    classes = tournament.classes.filter_by(is_active=True).all()
    teams_by_cat = {c.id: c.teams.filter_by(is_active=True).all() for c in cats}
    all_teams_inc_disq = tournament.all_teams_including_disqualified
    return render_template('manage.html', **_manage_ctx(tournament, 'teams', teams_by_cat=teams_by_cat, all_teams_inc_disq=all_teams_inc_disq))

@app.route('/tournament/<int:tournament_id>/team/create', methods=['POST'])
@login_required
@owner_or_helper
def create_team(tournament):
    cat_id = int(request.form.get('category_id', 0))
    class_id_raw = request.form.get('class_id', '').strip()
    name = request.form.get('name', '').strip()

    if not name or not cat_id or not class_id_raw:
        flash('Preencha todos os campos (nome, modalidade, turma/série).', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)

    # Handle "Todas as turmas da Xª Série" (NEW_SERIE_X)
    if class_id_raw.startswith('NEW_SERIE_'):
        series_number = int(class_id_raw.replace('NEW_SERIE_', ''))
        sc = SchoolClass.query.filter_by(
            tournament_id=tournament.id,
            series_number=series_number,
            letter='SERIE'
        ).first()
        if not sc:
            sc = SchoolClass(tournament_id=tournament.id, series_number=series_number, letter='SERIE', is_custom=True)
            db.session.add(sc); db.session.flush()
    else:
        class_id = int(class_id_raw)
        sc = SchoolClass.query.get_or_404(class_id)
        if sc.tournament_id != tournament.id: abort(403)

    # Verifica limite de equipes da modalidade
    if cat.is_full:
        flash(f'Limite atingido: a modalidade "{cat.name}" já tem {cat.max_teams} equipes (máx).', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    # Verifica conflito: mesma modalidade na mesma turma/série
    conflict = check_team_conflict(tournament.id, cat.id, sc.id)
    if conflict:
        flash(f'Conflito: já existe a equipe "{conflict.name}" na modalidade "{cat.name}" para a turma {sc.name}.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    t = Team(name=name, category_id=cat.id, school_class_id=sc.id)
    db.session.add(t); db.session.flush()
    db.session.add(Ranking(tournament_id=tournament.id, category_id=cat.id, team_id=t.id))
    db.session.commit()
    flash('Equipe criada.', 'success')
    return redirect(url_for('teams', tournament_id=tournament.id))

# ============================================================
# CRIAR EQUIPE COM MÚLTIPLAS TURMAS (checkboxes) - cria turma combinada automaticamente
# ============================================================
@app.route('/tournament/<int:tournament_id>/team/create-multi', methods=['POST'])
@login_required
@owner_or_helper
def create_team_multi_class(tournament):
    name = request.form.get('name', '').strip()
    cat_id_raw = request.form.get('category_id', '').strip()
    class_ids = request.form.getlist('class_ids')

    try:
        cat_id = int(cat_id_raw) if cat_id_raw else 0
    except ValueError:
        cat_id = 0

    if not name or not cat_id or len(class_ids) < 2:
        flash('Informe nome, modalidade e selecione pelo menos 2 turmas.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)

    # Busca as turmas selecionadas
    classes = SchoolClass.query.filter(SchoolClass.id.in_(class_ids)).all()
    if len(classes) != len(class_ids):
        flash('Uma ou mais turmas não encontradas.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    for c in classes:
        if c.tournament_id != tournament.id:
            flash('Turma de outro torneio.', 'danger')
            return redirect(url_for('teams', tournament_id=tournament.id))
        if c.is_combined:
            flash('Não pode usar turma já combinada.', 'danger')
            return redirect(url_for('teams', tournament_id=tournament.id))

    # Cria turma combinada automaticamente
    import json
    main_series = classes[0].series_number
    combined_sc = SchoolClass(
        tournament_id=tournament.id,
        series_number=main_series,
        letter='COMB',
        is_custom=True,
        is_combined=True,
        combined_class_ids=json.dumps([c.id for c in classes])
    )
    db.session.add(combined_sc); db.session.flush()

    # Verifica limite de equipes da modalidade
    if cat.is_full:
        flash(f'Limite atingido: a modalidade "{cat.name}" já tem {cat.max_teams} equipes (máx).', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    # Verifica conflito
    conflict = check_team_conflict(tournament.id, cat.id, combined_sc.id)
    if conflict:
        flash(f'Conflito: já existe a equipe "{conflict.name}" na modalidade "{cat.name}" para esta combinação.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    # Cria a equipe
    team = Team(name=name, category_id=cat.id, school_class_id=combined_sc.id)
    db.session.add(team); db.session.flush()
    db.session.add(Ranking(tournament_id=tournament.id, category_id=cat.id, team_id=team.id))
    db.session.commit()
    flash(f'Equipe "{name}" criada com turma combinada de {len(classes)} turmas.', 'success')
    return redirect(url_for('teams', tournament_id=tournament.id))

# ============================================================
# MULTI TEAM CREATION (Admin/Helper) - Vários nomes de uma vez
# Cada linha = uma equipe. Admin escolhe série/turma para cada uma OU
# usa série/turma comum para todas (mas só 1 por série na mesma modalidade).
# ============================================================
@app.route('/tournament/<int:tournament_id>/teams/multi', methods=['POST'])
@login_required
@owner_or_helper
def multi_create_teams(tournament):
    """Cria várias equipes de uma vez: textarea com um nome por linha.
    Usa class_id (SchoolClass) selecionada para atribuir turma automaticamente a todas as equipes."""
    cat_id_str = request.form.get('category_id', '').strip()
    try:
        cat_id = int(cat_id_str) if cat_id_str else 0
    except ValueError:
        cat_id = 0
    names_text = request.form.get('names', '').strip()

    # Obrigatório: class_id (SchoolClass)
    class_id_str = request.form.get('class_id', '').strip()
    try:
        class_id = int(class_id_str) if class_id_str else 0
    except ValueError:
        class_id = 0

    if not cat_id or not names_text or not class_id:
        flash('Selecione a modalidade, a turma/série e informe os nomes (um por linha).', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)

    sc = SchoolClass.query.get_or_404(class_id)
    if sc.tournament_id != tournament.id: abort(403)

    names = [n.strip() for n in names_text.split('\n') if n.strip() and len(n.strip()) >= 3]
    if not names:
        flash('Informe nomes válidos (mín. 3 caracteres, um por linha).', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    if len(names) > 20:
        flash('Máximo 20 equipes por vez.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    # Verifica limite da modalidade
    if cat.has_team_limit and cat.teams_count + len(names) > cat.max_teams:
        flash(f'Limite excedido: "{cat.name}" tem {cat.max_teams} vagas, {cat.teams_count} usadas, sobram {cat.teams_remaining}. Você tentou criar {len(names)}.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    created, errors = 0, []
    for name in names:
        # Verifica se já existe equipe com esse nome na modalidade
        existing = Team.query.filter_by(category_id=cat.id, name=name, is_active=True).first()
        if existing:
            errors.append(f'"{name}" já existe nesta modalidade')
            continue

        # Verifica conflito de turma
        conflict = check_team_conflict(tournament.id, cat.id, sc.id)
        if conflict:
            errors.append(f'Conflito: já existe "{conflict.name}" na turma {sc.name} para "{cat.name}"')
            continue

        t = Team(name=name, category_id=cat.id, school_class_id=sc.id)
        db.session.add(t); db.session.flush()
        db.session.add(Ranking(tournament_id=tournament.id, category_id=cat.id, team_id=t.id))
        created += 1

    db.session.commit()
    msg = f'{created} equipe(s) criada(s) em "{cat.name}".'
    if created:
        msg += f' Turma atribuída: {sc.name}.'
    if errors:
        msg += ' Erros: ' + '; '.join(errors)
    flash(msg, 'success' if created else 'warning')
    return redirect(url_for('teams', tournament_id=tournament.id))


@app.route('/tournament/<int:tournament_id>/teams/multi-series', methods=['POST'])
@login_required
@owner_or_helper
def multi_create_teams_by_series(tournament):
    """Cria várias equipes de uma vez: nome = número da série (ex: "3").
    Cada equipe escolhe sua letra de turma (A, B, C...). Formulário dinâmico com JS."""
    cat_id_str = request.form.get('category_id', '').strip()
    try:
        cat_id = int(cat_id_str) if cat_id_str else 0
    except ValueError:
        cat_id = 0
    series_number_str = request.form.get('series_number', '').strip()
    try:
        series_number = int(series_number_str) if series_number_str else 0
    except ValueError:
        series_number = 0

    if not cat_id or not series_number:
        flash('Selecione a modalidade e a série.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)

    # Nome automático: apenas o número da série (ex: "3")
    auto_name = str(series_number)

    # Coleta todas as linhas do formulário dinâmico
    teams_data = []
    idx = 0
    while True:
        letter = request.form.get(f'team_letter_{idx}', '').upper().strip()
        members_text = request.form.get(f'team_members_{idx}', '').strip()
        if not letter and not members_text:
            break
        if letter or members_text:
            teams_data.append({
                'letter': letter,
                'members': [m.strip() for m in members_text.split(',') if m.strip()]
            })
        idx += 1

    if not teams_data:
        flash('Adicione pelo menos uma equipe.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    # Verifica limite da modalidade
    if cat.has_team_limit and cat.teams_count + len(teams_data) > cat.max_teams:
        flash(f'Limite excedido: "{cat.name}" tem {cat.max_teams} vagas, {cat.teams_count} usadas, sobram {cat.teams_remaining}. Você tentou criar {len(teams_data)}.', 'danger')
        return redirect(url_for('teams', tournament_id=tournament.id))

    created, errors = 0, []
    for td in teams_data:
        letter = td['letter']
        members = td['members']

        if not letter:
            errors.append('Letra da turma é obrigatória')
            continue

        # Busca ou cria a SchoolClass para esta série + letra
        sc = SchoolClass.query.filter_by(
            tournament_id=tournament.id,
            series_number=series_number,
            letter=letter
        ).first()
        if not sc:
            sc = SchoolClass(tournament_id=tournament.id, series_number=series_number, letter=letter, is_custom=True)
            db.session.add(sc); db.session.flush()

        # Verifica se já existe equipe com esse nome na modalidade
        existing = Team.query.filter_by(category_id=cat.id, name=auto_name, is_active=True).first()
        if existing:
            errors.append(f'Já existe equipe "{auto_name}" nesta modalidade (use outra letra de turma)')
            continue

        # Verifica conflito de turma
        conflict = check_team_conflict(tournament.id, cat.id, sc.id)
        if conflict:
            errors.append(f'Conflito: já existe "{conflict.name}" na turma {sc.name} para "{cat.name}"')
            continue

        # Cria a equipe (nome = número da série)
        t = Team(name=auto_name, category_id=cat.id, school_class_id=sc.id)
        db.session.add(t); db.session.flush()
        db.session.add(Ranking(tournament_id=tournament.id, category_id=cat.id, team_id=t.id))

        # Adiciona integrantes
        for m_name in members:
            if t.member_count < t.max_allowed:
                db.session.add(TeamMember(team_id=t.id, name=m_name, role='Jogador'))

        created += 1

    db.session.commit()
    msg = f'{created} equipe(s) criada(s) em "{cat.name}" (Série {series_number}).'
    if errors:
        msg += ' Erros: ' + '; '.join(errors)
    flash(msg, 'success' if created else 'warning')
    return redirect(url_for('teams', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/edit', methods=['POST'])
@login_required
@owner_or_helper
def edit_team(tournament, team_id):
    team = Team.query.get_or_404(team_id)
    if team.category.tournament_id != tournament.id: abort(403)
    form = TeamForm()
    cl = tournament.classes.filter_by(is_active=True).all()
    form.class_id.choices = [(c.id, f'{c.name} ({c.series})') for c in cl]
    if form.validate_on_submit():
        if team.category.brackets_generated:
            flash('Não pode editar: chaves já geradas.', 'danger')
            return redirect(url_for('teams', tournament_id=tournament.id))
        team.name = form.name.data
        team.school_class_id = form.class_id.data if form.class_id.data else None
        team.custom_class_name = form.custom_class.data.strip() or None
        team.updated_at = datetime.now(timezone.utc)

        # Verifica conflito se mudou de turma/modalidade
        if team.school_class_id:
            conflict = check_team_conflict(tournament.id, team.category_id, team.school_class_id, exclude_team_id=team.id)
            if conflict:
                flash(f'Conflito: já existe a equipe "{conflict.name}" na mesma modalidade e turma.', 'danger')
                return redirect(url_for('teams', tournament_id=tournament.id))

        db.session.commit()
        flash('Atualizada.', 'success')
    return redirect(url_for('teams', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/delete', methods=['POST'])
@login_required
@owner_or_helper
def delete_team(tournament, team_id):
    team = Team.query.get_or_404(team_id)
    if team.category.tournament_id != tournament.id: abort(403)
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('teams', tournament_id=tournament.id))
    db.session.delete(team); db.session.commit()
    flash('Excluída.', 'success')
    return redirect(url_for('teams', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/reset', methods=['POST'])
@login_required
@owner_or_helper
def reset_team(tournament, team_id):
    team = Team.query.get_or_404(team_id)
    if team.category.tournament_id != tournament.id: abort(403)
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('teams', tournament_id=tournament.id))
    team.reset_registration(current_user.id)
    flash('Inscrição resetada.', 'success')
    return redirect(url_for('teams', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/disqualify', methods=['POST'])
@login_required
@owner_or_helper
def disqualify_team(tournament, team_id):
    team = Team.query.get_or_404(team_id)
    if team.category.tournament_id != tournament.id: abort(403)
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('teams', tournament_id=tournament.id))
    reason = request.form.get('reason', '').strip()
    team.disqualified = True
    team.disqualified_reason = reason
    team.is_active = False  # Remove from active listings
    # Se for seed, remove seed
    if team.is_seed:
        Seed.query.filter_by(team_id=team.id).delete()
        team.is_seed = False
        team.seed_position = None
    db.session.commit()
    flash(f'Equipe "{team.name}" desclassificada.', 'warning')
    return redirect(url_for('teams', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/requalify', methods=['POST'])
@login_required
@owner_or_helper
def requalify_team(tournament, team_id):
    team = Team.query.get_or_404(team_id)
    if team.category.tournament_id != tournament.id: abort(403)
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('teams', tournament_id=tournament.id))
    team.disqualified = False
    team.disqualified_reason = None
    team.is_active = True
    db.session.commit()
    flash(f'Equipe "{team.name}" requalificada.', 'success')
    return redirect(url_for('teams', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/members')
@login_required
@owner_or_helper
def team_members(tournament, team_id):
    team = Team.query.get_or_404(team_id)
    if team.category.tournament_id != tournament.id: abort(403)
    members = team.members.all()
    return jsonify({'members': [{'id':m.id,'name':m.name,'role':m.role} for m in members]})

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/member/add', methods=['POST'])
@login_required
@owner_or_helper
def add_member(tournament, team_id):
    team = Team.query.get_or_404(team_id)
    if team.category.tournament_id != tournament.id: abort(403)
    if team.member_count >= team.max_allowed:
        return jsonify({'success':False, 'error': FM.TEAM_LIMIT.format(max=team.max_allowed)}), 400
    name = request.form.get('name','').strip()
    role = request.form.get('role','Jogador')
    if not name: return jsonify({'success':False,'error':'Nome obrigatório'}), 400
    m = TeamMember(team_id=team.id, name=name, role=role)
    db.session.add(m); db.session.commit()
    return jsonify({'success':True, 'member':{'id':m.id,'name':m.name,'role':m.role}})

@app.route('/tournament/<int:tournament_id>/team/<int:team_id>/member/<int:mid>/delete', methods=['POST'])
@login_required
@owner_or_helper
def delete_member(tournament, team_id, mid):
    m = TeamMember.query.get_or_404(mid)
    if m.team_id != team_id: abort(403)
    db.session.delete(m); db.session.commit()
    return jsonify({'success':True})

# ============================================================
# SEEDS (GLOBAL - 4 TOTAIS, UMA POR SÉRIE/TURMA)
# ============================================================
@app.route('/tournament/<int:tournament_id>/seeds')
@login_required
@owner_or_helper
def seeds(tournament):
    """4 Cabeças de chave globais (líderes de bloco).
    Uma por série/turma - não se enfrentam na primeira fase.
    Você escolhe manualmente quais séries/turmas são líderes de bloco."""
    # Pré-definidas: 1A, 1B, 2A, 2B, 3A, 3B + apenas séries (para modalidades que juntam turmas)
    PREDEFINED = [(1,'A'),(1,'B'),(2,'A'),(2,'B'),(3,'A'),(3,'B')]
    SERIES_ONLY = [(1, None), (2, None), (3, None)]  # Apenas série (sem letra)

    global_seeds = Seed.query.filter_by(tournament_id=tournament.id, category_id=None).order_by(Seed.position).all()
    used_positions = {s.position for s in global_seeds}
    available_positions = [p for p in range(1, 5) if p not in used_positions]

    # Séries/turmas já usadas como seed
    used_series = {s.school_class_id for s in global_seeds if s.school_class_id}

    # Busca todas as séries/turmas do torneio
    all_series = SchoolClass.query.filter_by(tournament_id=tournament.id).all()

    # Para cada série/turma PRÉ-DEFINIDA, busca ou cria a SchoolClass
    series_options = []
    for s_num, s_letter in PREDEFINED:
        sc = next((c for c in all_series if c.series_number == s_num and c.letter.upper() == s_letter), None)
        if not sc:
            sc = SchoolClass(tournament_id=tournament.id, series_number=s_num, letter=s_letter, is_custom=False)
            db.session.add(sc)
            db.session.flush()
            all_series.append(sc)

        teams_in_series = Team.query.join(Category).filter(
            Category.tournament_id == tournament.id,
            Team.school_class_id == sc.id,
            Team.is_active == True,
            Team.disqualified == False,
            Team.is_seed == False
        ).all()

        is_used = sc.id in used_series
        series_options.append({
            'series_number': s_num,
            'letter': s_letter,
            'label': f"{s_num}ª Série {s_letter}",
            'school_class': sc,
            'teams': teams_in_series,
            'is_used': is_used
        })

    # Adiciona opções de "apenas série" (para modalidades que juntam turmas)
    for s_num, _ in SERIES_ONLY:
        sc = next((c for c in all_series if c.series_number == s_num and c.letter == 'SERIE'), None)
        if not sc:
            sc = SchoolClass(tournament_id=tournament.id, series_number=s_num, letter='SERIE', is_custom=True)
            db.session.add(sc)
            db.session.flush()
            all_series.append(sc)

        # Busca times de TODAS as turmas dessa série (A, B, etc) que não são seed
        class_ids = [c.id for c in all_series if c.series_number == s_num and c.letter != 'SERIE']
        teams_in_series = Team.query.join(Category).filter(
            Category.tournament_id == tournament.id,
            Team.school_class_id.in_(class_ids) if class_ids else False,
            Team.is_active == True,
            Team.disqualified == False,
            Team.is_seed == False
        ).all()

        is_used = sc.id in used_series
        series_options.append({
            'series_number': s_num,
            'letter': None,
            'label': f"{s_num}ª Série (todas turmas)",
            'school_class': sc,
            'teams': teams_in_series,
            'is_used': is_used
        })

    db.session.commit()
    return render_template('manage.html', **_manage_ctx(tournament, 'seeds',
                           global_seeds=global_seeds,
                           available_positions=available_positions,
                           series_options=series_options))

@app.route('/tournament/<int:tournament_id>/seed/add', methods=['POST'])
@login_required
@owner_or_helper
def add_global_seed(tournament):
    """Adiciona uma das 4 cabeças de chave globais (líderes de bloco)."""
    if Seed.query.filter_by(tournament_id=tournament.id, category_id=None).count() >= 4:
        flash('Máximo 4 cabeças de chave globais (líderes de bloco).', 'danger')
        return redirect(url_for('seeds', tournament_id=tournament.id))

    pos = request.form.get('position', type=int)
    school_class_id = request.form.get('school_class_id', type=int)

    if not pos or not school_class_id:
        flash('Posição e série/turma são obrigatórios.', 'danger')
        return redirect(url_for('seeds', tournament_id=tournament.id))

    # Garante que a SchoolClass existe
    sc = SchoolClass.query.get(school_class_id)
    if not sc:
        flash('Série/turma inválida.', 'danger')
        return redirect(url_for('seeds', tournament_id=tournament.id))

    if Seed.query.filter_by(tournament_id=tournament.id, category_id=None, position=pos).first():
        flash('Posição ocupada.', 'danger')
        return redirect(url_for('seeds', tournament_id=tournament.id))

    # Verifica se já tem seed nessa série/turma
    if Seed.query.filter_by(tournament_id=tournament.id, category_id=None, school_class_id=school_class_id).first():
        flash(f'Já existe cabeça de chave da turma {sc.name}. Escolha outra série/turma.', 'danger')
        return redirect(url_for('seeds', tournament_id=tournament.id))

    # Seed definida apenas pela série/turma (sem equipe obrigatória)
    s = Seed(tournament_id=tournament.id, category_id=None, school_class_id=school_class_id, position=pos)
    db.session.add(s)
    db.session.commit()

    flash(f'Cabeça de chave {pos}ª definida para {sc.name} - Líder do bloco {pos}.', 'success')
    return redirect(url_for('seeds', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/seed/<int:sid>/remove', methods=['POST'])
@login_required
@owner_or_helper
def remove_global_seed(tournament, sid):
    s = Seed.query.get_or_404(sid)
    if s.tournament_id != tournament.id or s.category_id is not None:
        abort(403)
    if s.team:
        s.team.is_seed = False
        s.team.seed_position = None
    db.session.delete(s)
    db.session.commit()
    flash('Cabeça de chave removida.', 'success')
    return redirect(url_for('seeds', tournament_id=tournament.id))

# ============================================================
# BRACKETS (GLOBAL)
# ============================================================
@app.route('/tournament/<int:tournament_id>/brackets')
@login_required
@owner_or_helper
def brackets(tournament):
    rounds = {}
    global_matches = tournament.global_matches.order_by(Match.round_number, Match.match_number).all()
    for m in global_matches:
        rounds.setdefault(m.round_number, []).append(m)
    brackets_exist = len(global_matches) > 0
    total_teams = len(tournament.all_teams)
    return render_template('manage.html', **_manage_ctx(tournament, 'brackets',
                           rounds=rounds, brackets_exist=brackets_exist,
                           total_teams=total_teams))

@app.route('/tournament/<int:tournament_id>/brackets/generate', methods=['POST'])
@login_required
@owner_or_helper
def gen_global_brackets(tournament):
    total_teams = len(tournament.all_teams)
    if total_teams < 2:
        flash('Mínimo 2 equipes no torneio.', 'danger')
        return redirect(url_for('brackets', tournament_id=tournament.id))
    teams, size = gen_global_bracket_teams(tournament)
    create_global_matches(tournament, teams, size)
    flash(f'Chave global gerada: {total_teams} equipes em chave de {size}.', 'success')
    return redirect(url_for('brackets', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/brackets/clear', methods=['POST'])
@login_required
@owner_or_helper
def clear_global_brackets_route(tournament):
    if not confirm(request.form):
        flash('Confirme.', 'danger')
        return redirect(url_for('brackets', tournament_id=tournament.id))
    clear_global_brackets(tournament)
    flash('Chave global limpa.', 'success')
    return redirect(url_for('brackets', tournament_id=tournament.id))

# ============================================================
# BRACKETS (PER CATEGORY / MODALIDADE)
# ============================================================
@app.route('/tournament/<int:tournament_id>/brackets/category')
@login_required
@owner_or_helper
def category_brackets(tournament):
    cat_id = request.args.get('cat_id', type=int)
    cats = tournament.categories.filter_by(is_active=True).all()
    selected_cat = None
    rounds = {}
    brackets_exist = False
    total_teams = 0

    if cat_id:
        selected_cat = Category.query.get_or_404(cat_id)
        if selected_cat.tournament_id != tournament.id:
            abort(403)
        matches = selected_cat.matches.order_by(Match.round_number, Match.match_number).all()
        for m in matches:
            rounds.setdefault(m.round_number, []).append(m)
        brackets_exist = len(matches) > 0
        total_teams = selected_cat.teams.filter_by(is_active=True).count()

    return render_template('manage.html', **_manage_ctx(tournament, 'category_brackets',
                           categories=cats, selected_cat=selected_cat,
                           rounds=rounds, brackets_exist=brackets_exist,
                           total_teams=total_teams))

@app.route('/tournament/<int:tournament_id>/brackets/category/<int:cat_id>/generate', methods=['POST'])
@login_required
@owner_or_helper
def gen_category_brackets(tournament, cat_id):
    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)

    teams = list(cat.teams.filter_by(is_active=True, disqualified=False).all())
    if len(teams) < 2:
        flash(f'Mínimo 2 equipes ativas em "{cat.name}".', 'danger')
        return redirect(url_for('category_brackets', tournament_id=tournament.id, cat_id=cat_id))

    # Check for category seeds
    seeds = {s.position: s.team for s in cat.seeds.order_by(Seed.position).all()}
    non_seeds = [t for t in teams if t not in seeds.values()]
    random.shuffle(non_seeds)
    total = len(teams)
    size = 1
    while size < total: size *= 2
    pos_map = {1:0, 2:size//2, 3:size//4, 4:3*size//4}
    final = [None]*size
    for p, team in seeds.items():
        idx = pos_map.get(p, 0)
        final[idx] = team
    ni = 0
    for i in range(size):
        if final[i] is None:
            final[i] = non_seeds[ni] if ni < len(non_seeds) else None
            ni += 1

    create_matches(cat, final, size)
    flash(f'Chave de "{cat.name}" gerada: {total} equipes em chave de {size}.', 'success')
    return redirect(url_for('category_brackets', tournament_id=tournament.id, cat_id=cat_id))

@app.route('/tournament/<int:tournament_id>/brackets/category/<int:cat_id>/clear', methods=['POST'])
@login_required
@owner_or_helper
def clear_category_brackets(tournament, cat_id):
    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)
    if not confirm(request.form):
        flash('Confirme.', 'danger')
        return redirect(url_for('category_brackets', tournament_id=tournament.id, cat_id=cat_id))
    clear_brackets(cat)
    # Atualiza ranking global após limpar chave da categoria
    recalc_global_ranking(tournament)
    flash(f'Chave de "{cat.name}" limpa.', 'success')
    return redirect(url_for('category_brackets', tournament_id=tournament.id, cat_id=cat_id))

@app.route('/tournament/<int:tournament_id>/brackets/category/generate_all', methods=['POST'])
@login_required
@owner_or_helper
def gen_all_category_brackets(tournament):
    """Gera chaves para TODAS as modalidades de uma vez."""
    cats = tournament.categories.filter_by(is_active=True).all()
    generated = 0
    errors = []
    for cat in cats:
        teams = list(cat.teams.filter_by(is_active=True, disqualified=False).all())
        if len(teams) < 2:
            errors.append(f'"{cat.name}": mínimo 2 equipes (tem {len(teams)})')
            continue
        # Check for category seeds
        seeds = {s.position: s.team for s in cat.seeds.order_by(Seed.position).all()}
        non_seeds = [t for t in teams if t not in seeds.values()]
        random.shuffle(non_seeds)
        total = len(teams)
        size = 1
        while size < total: size *= 2
        pos_map = {1:0, 2:size//2, 3:size//4, 4:3*size//4}
        final = [None]*size
        for p, team in seeds.items():
            idx = pos_map.get(p, 0)
            if idx < size:
                final[idx] = team
        ni = 0
        for i in range(size):
            if final[i] is None:
                final[i] = non_seeds[ni] if ni < len(non_seeds) else None
                ni += 1
        # Verifica duplicatas
        seen = set()
        for i, t in enumerate(final):
            if t and t.id in seen:
                final[i] = None
            elif t:
                seen.add(t.id)
        create_matches(cat, final, size)
        generated += 1
    if generated:
        flash(f'{generated} chave(s) gerada(s) com sucesso.', 'success')
        # Atualiza ranking global após gerar chaves de todas as modalidades
        recalc_global_ranking(tournament)
    if errors:
        flash('Algumas modalidades não puderam ser geradas: ' + '; '.join(errors), 'warning')
    return redirect(url_for('category_brackets', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/match/category/<int:mid>/score', methods=['POST'])
@login_required
@owner_or_helper
def update_category_score(tournament, mid):
    m = Match.query.get_or_404(mid)
    if m.tournament_id != tournament.id or m.category_id is None: abort(403)
    s1 = request.form.get('score1', type=int)
    s2 = request.form.get('score2', type=int)
    if s1 is not None and m.team1_id: m.set_score(m.team1_id, s1, current_user.id)
    if s2 is not None and m.team2_id: m.set_score(m.team2_id, s2, current_user.id)
    if m.is_finished and m.winner_id:
        advance_winner(m, m.winner)
        recalc_all(m.category)
        # Atualiza ranking global somando pontos de todas as modalidades
        recalc_global_ranking(tournament)
    flash('Placar atualizado.', 'success')
    return redirect(url_for('category_brackets', tournament_id=tournament.id, category_id=m.category_id))

# ============================================================
# MATCH SCORE
# ============================================================
@app.route('/tournament/<int:tournament_id>/match/<int:mid>/score', methods=['POST'])
@login_required
@owner_or_helper
def update_score(tournament, mid):
    m = Match.query.get_or_404(mid)
    if m.tournament_id != tournament.id: abort(403)
    s1 = request.form.get('score1', type=int)
    s2 = request.form.get('score2', type=int)
    if s1 is not None and m.team1_id: m.set_score(m.team1_id, s1, current_user.id)
    if s2 is not None and m.team2_id: m.set_score(m.team2_id, s2, current_user.id)
    if m.is_finished and m.winner_id:
        if m.category_id is None:
            advance_global_winner(m, m.winner)
            recalc_global_ranking(tournament)
        else:
            advance_winner(m, m.winner)
            recalc_all(m.category)
            # Atualiza ranking global somando pontos de todas as modalidades
            recalc_global_ranking(tournament)
    flash('Placar atualizado.', 'success')
    if m.category_id is None:
        return redirect(url_for('brackets', tournament_id=tournament.id))
    return redirect(url_for('brackets', tournament_id=tournament.id, category_id=m.category_id))

# ============================================================
# RANKING (GLOBAL)
# ============================================================
@app.route('/tournament/<int:tournament_id>/ranking')
@login_required
@owner_or_helper
def ranking(tournament):
    for team in tournament.all_teams_including_disqualified:
        if not tournament.global_rankings.filter_by(team_id=team.id).first():
            db.session.add(Ranking(tournament_id=tournament.id, category_id=None, team_id=team.id))
    db.session.commit()
    ranks = tournament.global_rankings.order_by(Ranking.position).all()
    return render_template('manage.html', **_manage_ctx(tournament, 'ranking', ranks=ranks))

@app.route('/tournament/<int:tournament_id>/ranking/<int:rid>/edit', methods=['POST'])
@login_required
@owner_or_helper
def edit_ranking(tournament, rid):
    r = Ranking.query.get_or_404(rid)
    if r.tournament_id != tournament.id or r.category_id is not None: abort(403)
    form = RankingForm()
    if form.validate_on_submit():
        r.points = form.points.data or 0
        r.wins = form.wins.data or 0
        r.draws = form.draws.data or 0
        r.losses = form.losses.data or 0
        r.goals_for = form.gf.data or 0
        r.goals_against = form.ga.data or 0
        r.goal_difference = r.goals_for - r.goals_against
        r.is_manual = True
        r.updated_by = current_user.id
        r.updated_at = datetime.now(timezone.utc)
        db.session.commit()
        flash('Ranking manual atualizado.', 'success')
    return redirect(url_for('ranking', tournament_id=tournament.id))

# ============================================================
# ADMIN HELPERS
# ============================================================
@app.route('/tournament/<int:tournament_id>/admin')
@login_required
@owner_or_helper
def admin(tournament):
    all_users = User.query.filter(User.is_active==True, User.id!=current_user.id).all()
    helpers = list(tournament.helpers)
    return render_template('manage.html', **_manage_ctx(tournament, 'admin', all_users=all_users, helpers=helpers))

@app.route('/tournament/<int:tournament_id>/admin/add', methods=['POST'])
@login_required
@owner_only
def add_helper(tournament):
    uid = request.form.get('user_id', type=int)
    u = User.query.get_or_404(uid)
    if u in tournament.helpers: flash('Já é auxiliar.', 'warning')
    else: tournament.helpers.append(u); db.session.commit(); flash('Auxiliar adicionado.', 'success')
    return redirect(url_for('admin', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/admin/remove/<int:uid>', methods=['POST'])
@login_required
@owner_only
def remove_helper(tournament, uid):
    u = User.query.get_or_404(uid)
    if u not in tournament.helpers: abort(403)
    tournament.helpers.remove(u); db.session.commit()
    flash('Removido.', 'success')
    return redirect(url_for('admin', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/admin/toggle-registration', methods=['POST'])
@login_required
@owner_only
def toggle_registration(tournament):
    """Abre/fecha inscrições do torneio."""
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('admin', tournament_id=tournament.id))
    tournament.registration_open = not tournament.registration_open
    tournament.updated_at = datetime.now(timezone.utc)
    db.session.commit()
    status = 'abertas' if tournament.registration_open else 'fechadas'
    flash(f'Inscrições {status}.', 'success')
    return redirect(url_for('admin', tournament_id=tournament.id))

# ============================================================
# WALL / MURAL
# ============================================================
@app.route('/tournament/<int:tournament_id>/wall', methods=['GET','POST'])
@login_required
@owner_or_helper
def wall(tournament):
    form = WallPostForm()
    if form.validate_on_submit():
        p = WallPost(tournament_id=tournament.id, author_id=current_user.id,
                     title=form.title.data or None, content=form.content.data,
                     is_announcement=form.is_ann.data, is_public=form.is_pub.data)
        db.session.add(p); db.session.commit()
        flash('Publicado.', 'success')
        return redirect(url_for('wall', tournament_id=tournament.id))
    posts = tournament.wall_posts.order_by(WallPost.is_announcement.desc(), WallPost.created_at.desc()).all()
    return render_template('manage.html', **_manage_ctx(tournament, 'wall', posts=posts, wall_form=form))

@app.route('/tournament/<int:tournament_id>/wall/<int:pid>/delete', methods=['POST'])
@login_required
@owner_or_helper
def delete_wall_post(tournament, pid):
    p = WallPost.query.get_or_404(pid)
    if p.tournament_id != tournament.id: abort(403)
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('wall', tournament_id=tournament.id))
    db.session.delete(p); db.session.commit()
    flash('Removido.', 'success')
    return redirect(url_for('wall', tournament_id=tournament.id))

# ============================================================
# TEST CHAMPIONSHIP
# ============================================================
@app.route('/tournament/<int:tournament_id>/test')
@login_required
@owner_or_helper
def test_champ(tournament):
    return render_template('manage.html', **_manage_ctx(tournament, 'test'))

@app.route('/tournament/<int:tournament_id>/test/simulate', methods=['POST'])
@login_required
@owner_or_helper
def test_simulate(tournament):
    total = len(tournament.all_teams)
    if total < 2: flash('Precisa de pelo menos 2 equipes.', 'danger'); return redirect(url_for('test_champ', tournament_id=tournament.id))
    if not tournament.global_matches.first():
        teams, size = gen_global_bracket_teams(tournament)
        create_global_matches(tournament, teams, size)
    # Simula placares aleatórios
    for m in tournament.global_matches.order_by(Match.round_number, Match.match_number):
        if m.is_bye:
            # BYE já está resolvido (winner definido na geração da chave)
            continue
        if m.team1_id and m.team2_id and not m.is_finished:
            s1 = random.randint(0, 5)
            s2 = random.randint(0, 5)
            while s1 == s2:
                s2 = random.randint(0, 5)
            m.set_score(m.team1_id, s1, current_user.id)
            m.set_score(m.team2_id, s2, current_user.id)
            w = m.team1 if s1 > s2 else m.team2
            m.winner_id = w.id
            m.is_finished = True
            m.finished_at = datetime.now(timezone.utc)
            db.session.commit()
            if m.category_id is None:
                advance_global_winner(m, w)
    recalc_global_ranking(tournament)
    flash('Simulação completa!', 'success')
    return redirect(url_for('test_champ', tournament_id=tournament.id))

@app.route('/tournament/<int:tournament_id>/test/clear', methods=['POST'])
@login_required
@owner_or_helper
def test_clear(tournament):
    if not confirm(request.form): flash('Confirme.', 'danger'); return redirect(url_for('test_champ', tournament_id=tournament.id))
    Match.query.filter_by(tournament_id=tournament.id, category_id=None).delete()
    tournament.global_rankings.delete()
    for t in tournament.all_teams:
        t.is_seed = False; t.seed_position = None
    Seed.query.filter_by(tournament_id=tournament.id, category_id=None).delete()
    tournament.brackets_generated_at = None
    db.session.commit()
    flash('Limpo.', 'success')
    return redirect(url_for('test_champ', tournament_id=tournament.id))

# ============================================================
# FINISH TOURNAMENT / RESUMO FINAL
# ============================================================
@app.route('/tournament/<int:tournament_id>/finish', methods=['GET','POST'])
@login_required
@owner_or_helper
def finish_tournament(tournament):
    """Encerra o campeonato e gera resumo final."""
    if request.method == 'POST':
        if not confirm(request.form):
            flash('Confirme o encerramento.', 'danger')
            return redirect(url_for('finish_tournament', tournament_id=tournament.id))
        if tournament.is_finished:
            flash('Campeonato já está encerrado.', 'warning')
            return redirect(url_for('finish_tournament', tournament_id=tournament.id))

        tournament.is_finished = True
        tournament.finished_at = datetime.now(timezone.utc)
        tournament.is_active = False  # Desativa inscrições públicas
        tournament.allow_guest_access = False
        db.session.commit()
        flash('Campeonato encerrado com sucesso! Resumo final gerado.', 'success')
        return redirect(url_for('tournament_summary', tournament_id=tournament.id))

    # GET: redireciona para a aba Visão Geral (o botão está lá)
    flash('Use o botão "Encerrar Campeonato" na aba Visão Geral.', 'info')
    return redirect(url_for('manage_tournament', tournament_id=tournament.id, tab='overview'))

@app.route('/tournament/<int:tournament_id>/summary')
@login_required
@owner_or_helper
def tournament_summary(tournament):
    """Resumo final detalhado do campeonato encerrado."""
    if not tournament.is_finished:
        flash('Campeonato ainda não foi encerrado.', 'warning')
        return redirect(url_for('manage_tournament', tournament_id=tournament.id))

    # Estatísticas gerais
    total_teams = len(tournament.all_teams_including_disqualified)
    total_matches = tournament.global_matches.count()
    finished_matches = tournament.global_matches.filter_by(is_finished=True).count()
    total_goals = sum(
        (m.get_score(m.team1_id) or 0) + (m.get_score(m.team2_id) or 0)
        for m in tournament.global_matches.filter_by(is_finished=True).all()
    )

    # Por modalidade
    cats_stats = []
    for cat in tournament.categories.filter_by(is_active=True).all():
        teams = cat.teams.filter_by(is_active=True).all()
        matches = cat.matches.filter_by(is_finished=True).all()
        cat_goals = sum((m.get_score(m.team1_id) or 0) + (m.get_score(m.team2_id) or 0) for m in matches)
        cats_stats.append({
            'category': cat,
            'teams_count': len(teams),
            'matches_count': len(matches),
            'goals_count': cat_goals,
            'champion': cat.rankings.filter_by(position=1).first().team if cat.rankings.filter_by(position=1).first() else None
        })

    # Top 3 global
    top3 = tournament.global_rankings.filter(Ranking.position <= 3).order_by(Ranking.position).all()

    # Artilharia global (quem fez mais gols)
    # Como não temos artilheiro individual, usamos gols por equipe
    top_scorers = tournament.global_rankings.order_by(Ranking.goals_for.desc()).limit(5).all()

    # Melhor defesa (menos gols sofridos)
    best_defense = tournament.global_rankings.filter(Ranking.matches_played > 0).order_by(Ranking.goals_against.asc()).limit(3).all()

    return render_template('manage.html', **_manage_ctx(tournament, 'summary',
                       total_teams=total_teams,
                       total_matches=total_matches,
                       finished_matches=finished_matches,
                       total_goals=total_goals,
                       cats_stats=cats_stats,
                       top3=top3,
                       top_scorers=top_scorers,
                       best_defense=best_defense))

@app.route('/tournament/<int:tournament_id>/summary/pdf')
@login_required
@owner_or_helper
def export_summary_pdf(tournament):
    """Exporta o resumo final do campeonato para PDF."""
    if not tournament.is_finished:
        abort(403)

    total_teams = len(tournament.all_teams_including_disqualified)
    total_matches = tournament.global_matches.count()
    finished_matches = tournament.global_matches.filter_by(is_finished=True).count()
    total_goals = sum(
        (m.get_score(m.team1_id) or 0) + (m.get_score(m.team2_id) or 0)
        for m in tournament.global_matches.filter_by(is_finished=True).all()
    )

    cats_stats = []
    for cat in tournament.categories.filter_by(is_active=True).all():
        teams = cat.teams.filter_by(is_active=True).all()
        matches = cat.matches.filter_by(is_finished=True).all()
        cat_goals = sum((m.get_score(m.team1_id) or 0) + (m.get_score(m.team2_id) or 0) for m in matches)
        champ = cat.rankings.filter_by(position=1).first()
        cats_stats.append({
            'category': cat,
            'teams_count': len(teams),
            'matches_count': len(matches),
            'goals_count': cat_goals,
            'champion': champ.team if champ else None
        })

    top3 = tournament.global_rankings.filter(Ranking.position <= 3).order_by(Ranking.position).all()
    top_scorers = tournament.global_rankings.order_by(Ranking.goals_for.desc()).limit(5).all()
    best_defense = tournament.global_rankings.filter(Ranking.matches_played > 0).order_by(Ranking.goals_against.asc()).limit(3).all()

    pdf = TournamentPDF()
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.tournament_title(tournament, 'Resumo Final do Campeonato')

    # Status
    pdf.set_font('Helvetica', 'B', 12)
    pdf.set_text_color(23, 162, 74)
    pdf.cell(0, 8, 'CAMPEONATO ENCERRADO', align='C', new_x="LMARGIN", new_y="NEXT")
    pdf.set_font('Helvetica', '', 9)
    pdf.set_text_color(85, 85, 85)
    pdf.cell(0, 5, f'Encerrado em: {tournament.finished_at.strftime("%d/%m/%Y %H:%M") if tournament.finished_at else "N/A"}', align='C', new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    # Estatísticas gerais
    pdf.set_font('Helvetica', 'B', 10)
    pdf.set_text_color(44, 62, 80)
    pdf.cell(0, 6, 'Estatísticas Gerais', new_x="LMARGIN", new_y="NEXT")
    pdf.set_font('Helvetica', '', 8)
    pdf.set_text_color(30, 30, 30)
    stats = [
        ('Total de equipes', str(total_teams)),
        ('Total de partidas', str(total_matches)),
        ('Partidas finalizadas', str(finished_matches)),
        ('Total de gols', str(total_goals)),
        ('Média de gols/partida', f'{total_goals/finished_matches:.2f}' if finished_matches > 0 else '0.00'),
    ]
    for label, val in stats:
        pdf.cell(80, 5, label)
        pdf.cell(0, 5, val, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)

    # Por modalidade
    pdf.set_font('Helvetica', 'B', 10)
    pdf.set_text_color(44, 62, 80)
    pdf.cell(0, 6, 'Por Modalidade', new_x="LMARGIN", new_y="NEXT")

    col_w = [60, 25, 30, 25, 50]
    headers = ['Modalidade', 'Equipes', 'Partidas', 'Gols', 'Campeão']
    pdf.set_font('Helvetica', 'B', 7)
    pdf.set_fill_color(44, 62, 80)
    pdf.set_text_color(255, 255, 255)
    for i, h in enumerate(headers):
        pdf.cell(col_w[i], 5, h, border=1, align='C', fill=True)
    pdf.ln()

    pdf.set_font('Helvetica', '', 7)
    fill = False
    for cs in cats_stats:
        if fill:
            pdf.set_fill_color(248, 249, 250)
        else:
            pdf.set_fill_color(255, 255, 255)
        pdf.cell(col_w[0], 5, cs['category'].name[:30], border=1, fill=True)
        pdf.cell(col_w[1], 5, str(cs['teams_count']), border=1, align='C', fill=True)
        pdf.cell(col_w[2], 5, str(cs['matches_count']), border=1, align='C', fill=True)
        pdf.cell(col_w[3], 5, str(cs['goals_count']), border=1, align='C', fill=True)
        pdf.cell(col_w[4], 5, cs['champion'].name[:25] if cs['champion'] else '-', border=1, align='C', fill=True)
        pdf.ln()
        fill = not fill
    pdf.ln(3)

    # Pódio Global
    pdf.set_font('Helvetica', 'B', 10)
    pdf.set_text_color(44, 62, 80)
    pdf.cell(0, 6, 'Pódio Global (Top 3)', new_x="LMARGIN", new_y="NEXT")

    podium_col = [15, 50, 30, 15, 15, 15, 15, 15, 15]
    podium_headers = ['Pos.', 'Equipe', 'Modalidade', 'Pts', 'J', 'V', 'E', 'D', 'SG']
    pdf.set_font('Helvetica', 'B', 7)
    pdf.set_fill_color(44, 62, 80)
    pdf.set_text_color(255, 255, 255)
    for i, h in enumerate(podium_headers):
        pdf.cell(podium_col[i], 5, h, border=1, align='C', fill=True)
    pdf.ln()

    pdf.set_font('Helvetica', '', 7)
    medals = ['1º', '2º', '3º']
    for idx, r in enumerate(top3):
        color = (255, 243, 205) if idx == 0 else (226, 227, 229) if idx == 1 else (245, 230, 204)
        pdf.set_fill_color(*color)
        pdf.cell(podium_col[0], 5, f"{medals[idx]} {r.position}", border=1, align='C', fill=True)
        pdf.cell(podium_col[1], 5, r.team.name[:25], border=1, fill=True)
        pdf.cell(podium_col[2], 5, r.team.category.name[:15], border=1, align='C', fill=True)
        pdf.cell(podium_col[3], 5, str(r.points), border=1, align='C', fill=True)
        pdf.cell(podium_col[4], 5, str(r.matches_played), border=1, align='C', fill=True)
        pdf.cell(podium_col[5], 5, str(r.wins), border=1, align='C', fill=True)
        pdf.cell(podium_col[6], 5, str(r.draws), border=1, align='C', fill=True)
        pdf.cell(podium_col[7], 5, str(r.losses), border=1, align='C', fill=True)
        pdf.cell(podium_col[8], 5, str(r.goal_difference), border=1, align='C', fill=True)
        pdf.ln()
    pdf.ln(3)

    # Artilheiros (top 5 equipes com mais gols)
    pdf.set_font('Helvetica', 'B', 10)
    pdf.set_text_color(44, 62, 80)
    pdf.cell(0, 6, 'Maiores Marcadores (Equipes)', new_x="LMARGIN", new_y="NEXT")

    scorer_col = [15, 55, 30, 15, 15]
    scorer_headers = ['Pos.', 'Equipe', 'Modalidade', 'GP', 'J']
    pdf.set_font('Helvetica', 'B', 7)
    pdf.set_fill_color(44, 62, 80)
    pdf.set_text_color(255, 255, 255)
    for i, h in enumerate(scorer_headers):
        pdf.cell(scorer_col[i], 5, h, border=1, align='C', fill=True)
    pdf.ln()

    pdf.set_font('Helvetica', '', 7)
    for idx, r in enumerate(top_scorers):
        pdf.cell(scorer_col[0], 5, str(idx+1), border=1, align='C')
        pdf.cell(scorer_col[1], 5, r.team.name[:30], border=1)
        pdf.cell(scorer_col[2], 5, r.team.category.name[:15], border=1, align='C')
        pdf.cell(scorer_col[3], 5, str(r.goals_for), border=1, align='C')
        pdf.cell(scorer_col[4], 5, str(r.matches_played), border=1, align='C')
        pdf.ln()
    pdf.ln(3)

    # Melhor defesa
    pdf.set_font('Helvetica', 'B', 10)
    pdf.set_text_color(44, 62, 80)
    pdf.cell(0, 6, 'Melhores Defesas (Menos Gols Sofridos)', new_x="LMARGIN", new_y="NEXT")

    def_col = [15, 55, 30, 15, 15]
    def_headers = ['Pos.', 'Equipe', 'Modalidade', 'GC', 'J']
    pdf.set_font('Helvetica', 'B', 7)
    pdf.set_fill_color(44, 62, 80)
    pdf.set_text_color(255, 255, 255)
    for i, h in enumerate(def_headers):
        pdf.cell(def_col[i], 5, h, border=1, align='C', fill=True)
    pdf.ln()

    pdf.set_font('Helvetica', '', 7)
    for idx, r in enumerate(best_defense):
        pdf.cell(def_col[0], 5, str(idx+1), border=1, align='C')
        pdf.cell(def_col[1], 5, r.team.name[:30], border=1)
        pdf.cell(def_col[2], 5, r.team.category.name[:15], border=1, align='C')
        pdf.cell(def_col[3], 5, str(r.goals_against), border=1, align='C')
        pdf.cell(def_col[4], 5, str(r.matches_played), border=1, align='C')
        pdf.ln()

    buffer = BytesIO()
    pdf.output(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = f'attachment; filename="resumo_final_{tournament.access_code}.pdf"'
    return response

@app.route('/tournament/<int:tournament_id>/reopen', methods=['POST'])
@login_required
@owner_only
def reopen_tournament(tournament):
    """Reabre um campeonato encerrado (apenas owner)."""
    if not tournament.is_finished:
        flash('Campeonato não está encerrado.', 'warning')
        return redirect(url_for('manage_tournament', tournament_id=tournament.id))
    if not confirm(request.form):
        flash('Confirme.', 'danger')
        return redirect(url_for('tournament_summary', tournament_id=tournament.id))

    tournament.is_finished = False
    tournament.finished_at = None
    tournament.is_active = True
    tournament.allow_guest_access = True
    db.session.commit()
    flash('Campeonato reaberto.', 'success')
    return redirect(url_for('manage_tournament', tournament_id=tournament.id))

# ============================================================
# PUBLIC / GUEST ACCESS
# ============================================================
@app.route('/guest', methods=['GET','POST'])
def guest_enter():
    form = GuestEnterForm()
    if form.validate_on_submit():
        t = Tournament.query.filter_by(access_code=form.code.data.upper(), is_active=True, allow_guest_access=True).first()
        if t:
            session['guest_tid'] = t.id
            return redirect(url_for('public_view', tournament_id=t.id))
        flash(FM.INVALID_CODE, 'danger')
    return render_template('public_tournament.html', page='enter', form=form)

@app.route('/guest/my-tournaments')
def guest_my_tournaments():
    """Lista torneios onde o usuário tem equipes inscritas (identificado por email na sessão)."""
    guest_email = session.get('guest_email')
    if not guest_email:
        flash('Faça login em um torneio primeiro para ver seus torneios.', 'info')
        return redirect(url_for('guest_enter'))

    # Busca times do email
    teams = Team.query.filter_by(guest_email=guest_email, is_active=True).all()
    tournament_ids = list(set(t.category.tournament_id for t in teams))
    tournaments = Tournament.query.filter(Tournament.id.in_(tournament_ids)).all()

    # Agrupa times por torneio
    teams_by_tournament = {}
    for team in teams:
        tid = team.category.tournament_id
        teams_by_tournament.setdefault(tid, []).append(team)

    return render_template('public_tournament.html', page='my_tournaments',
                           tournaments=tournaments, teams_by_tournament=teams_by_tournament,
                           guest_email=guest_email)

@app.route('/tournament/<int:tournament_id>/my-teams')
def guest_my_teams(tournament_id):
    """Mostra equipes do usuário inscrito neste torneio específico."""
    guest_email = session.get('guest_email')
    if not guest_email:
        flash('Sessão expirada. Entre no torneio novamente.', 'warning')
        return redirect(url_for('guest_enter'))

    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access and not t.is_finished: abort(403)

    # Busca times do usuário neste torneio
    teams = Team.query.join(Category).filter(
        Team.guest_email == guest_email,
        Team.is_active == True,
        Category.tournament_id == tournament_id
    ).all()

    # Agrupa por categoria
    teams_by_cat = {}
    for team in teams:
        teams_by_cat.setdefault(team.category_id, []).append(team)

    cats = t.categories.filter_by(is_active=True).all()

    return render_template('public_tournament.html', page='my_teams',
                           tournament=t, teams_by_cat=teams_by_cat, cats=cats,
                           guest_email=guest_email)

@app.route('/tournament/<int:tournament_id>/public')
def public_view(tournament_id):
    t = Tournament.query.get_or_404(tournament_id)
    # Permitir visualização de torneios finalizados, mas bloquear inscrições
    if not t.allow_guest_access and not t.is_finished: abort(403)
    if session.get('guest_tid') != tournament_id: return redirect(url_for('guest_enter'))
    rounds = {}
    global_matches = t.global_matches.order_by(Match.round_number, Match.match_number).all()
    for m in global_matches:
        rounds.setdefault(m.round_number, []).append(m)
    global_brackets_exist = len(global_matches) > 0
    ranks = t.global_rankings.order_by(Ranking.position).all()
    posts = t.wall_posts.filter_by(is_public=True).order_by(WallPost.created_at.desc()).limit(20).all()

    # Agrupa times por categoria para a aba "Equipes"
    teams = t.all_teams_including_disqualified
    teams_by_cat = {}
    for team in teams:
        teams_by_cat.setdefault(team.category_id, []).append(team)

    cats = t.categories.filter_by(is_active=True).all()

    return render_template('public_tournament.html', page='view', tournament=t,
                           rounds=rounds, ranks=ranks, posts=posts,
                           global_brackets_exist=global_brackets_exist,
                           teams_by_cat=teams_by_cat, cats=cats)

# ============================================================
# GUEST REGISTRATION (Inscrição pública de equipes)
# ============================================================
@app.route('/tournament/<int:tournament_id>/register', methods=['GET','POST'])
def guest_register(tournament_id):
    """Página para convidados inscreverem suas equipes.
    Escolhe modalidade e turma/série (inclui turmas combinadas). Nome da equipe é gerado automaticamente.
    Integrantes são adicionados DEPOIS via token de acesso."""
    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access or not t.is_active or not t.registration_open: abort(403)
    if session.get('guest_tid') != tournament_id: return redirect(url_for('guest_enter'))

    cats = t.categories.filter_by(is_active=True).all()
    classes = t.classes.filter_by(is_active=True).all()

    # Busca turmas já ocupadas por categoria (para esconder no select)
    # Retorna dict {category_id: set(class_ids)}
    from collections import defaultdict
    taken_classes = defaultdict(set)
    teams = Team.query.join(Category).filter(
        Team.is_active == True,
        Category.tournament_id == t.id
    ).all()
    for team in teams:
        taken_classes[team.category_id].add(team.school_class_id)

    if request.method == 'POST':
        email = request.form.get('email', '').strip()
        cat_id = int(request.form.get('category_id', 0))
        class_id_raw = request.form.get('class_id', '').strip()

        if not email or not cat_id or not class_id_raw:
            flash('Preencha todos os campos obrigatórios.', 'danger')
            return render_template('public_tournament.html', page='register', tournament=t, cats=cats, classes=classes, taken_classes=taken_classes)

        # Valida email simples
        if '@' not in email:
            flash('Email inválido.', 'danger')
            return render_template('public_tournament.html', page='register', tournament=t, cats=cats, classes=classes, taken_classes=taken_classes)

        cat = Category.query.get_or_404(cat_id)
        if cat.tournament_id != t.id: abort(403)

        # Handle NEW_SERIE_X (criar turma "todas da série" se não existir)
        if class_id_raw.startswith('NEW_SERIE_'):
            series_number = int(class_id_raw.replace('NEW_SERIE_', ''))
            sc = SchoolClass.query.filter_by(
                tournament_id=t.id,
                series_number=series_number,
                letter='SERIE'
            ).first()
            if not sc:
                sc = SchoolClass(tournament_id=t.id, series_number=series_number, letter='SERIE', is_custom=True)
                db.session.add(sc); db.session.flush()
        else:
            class_id = int(class_id_raw)
            sc = SchoolClass.query.get_or_404(class_id)
            if sc.tournament_id != t.id: abort(403)

        # Verifica conflito (já tem equipe nessa modalidade + turma)
        conflict = check_team_conflict(t.id, cat.id, sc.id)
        if conflict:
            flash(f'Já existe uma equipe cadastrada na modalidade "{cat.name}" para a turma {sc.name}.', 'danger')
            return render_template('public_tournament.html', page='register', tournament=t, cats=cats, classes=classes, taken_classes=taken_classes)

        # Nome automático: usa o nome da turma
        auto_name = f'{sc.name} - {cat.name}'

        # Cria a equipe com token de acesso para o convidado gerenciar depois
        import secrets
        guest_token = secrets.token_urlsafe(16)
        team = Team(name=auto_name, category_id=cat.id, school_class_id=sc.id,
                    guest_email=email, guest_token=guest_token)
        db.session.add(team); db.session.flush()

        db.session.add(Ranking(tournament_id=t.id, category_id=cat.id, team_id=team.id))
        db.session.commit()

        # Guarda token na sessão para o convidado poder editar depois
        session[f'guest_team_{team.id}'] = guest_token
        session['guest_email'] = email
        session['guest_tid'] = t.id

        flash(f'Equipe inscrita com sucesso! Use este código para adicionar integrantes: <strong>{guest_token}</strong>', 'success')
        return redirect(url_for('guest_team_manage', tournament_id=t.id, token=guest_token))

    return render_template('public_tournament.html', page='register', tournament=t, cats=cats, classes=classes, taken_classes=taken_classes)

# ============================================================
# GUEST REGISTRATION MULTI-CLASS (checkboxes) - cria turma combinada automaticamente
# ============================================================
@app.route('/tournament/<int:tournament_id>/register-multi', methods=['POST'])
def guest_register_multi(tournament_id):
    """Inscrição pública com múltiplas turmas (checkboxes)."""
    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access or not t.is_active or not t.registration_open: abort(403)
    if session.get('guest_tid') != tournament_id: return redirect(url_for('guest_enter'))

    email = request.form.get('email', '').strip()
    cat_id_raw = request.form.get('category_id', '').strip()
    class_ids = request.form.getlist('class_ids')

    try:
        cat_id = int(cat_id_raw) if cat_id_raw else 0
    except ValueError:
        cat_id = 0

    if not email or not cat_id or len(class_ids) < 2:
        flash('Preencha email, modalidade e selecione pelo menos 2 turmas.', 'danger')
        return redirect(url_for('guest_register', tournament_id=tournament_id))

    if '@' not in email:
        flash('Email inválido.', 'danger')
        return redirect(url_for('guest_register', tournament_id=tournament_id))

    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != t.id: abort(403)

    # Busca as turmas selecionadas
    classes = SchoolClass.query.filter(SchoolClass.id.in_(class_ids)).all()
    if len(classes) != len(class_ids):
        flash('Uma ou mais turmas não encontradas.', 'danger')
        return redirect(url_for('guest_register', tournament_id=tournament_id))

    for c in classes:
        if c.tournament_id != t.id:
            flash('Turma de outro torneio.', 'danger')
            return redirect(url_for('guest_register', tournament_id=tournament_id))
        if c.is_combined:
            flash('Não pode usar turma já combinada.', 'danger')
            return redirect(url_for('guest_register', tournament_id=tournament_id))

    # Cria turma combinada automaticamente
    import json
    main_series = classes[0].series_number
    combined_sc = SchoolClass(
        tournament_id=t.id,
        series_number=main_series,
        letter='COMB',
        is_custom=True,
        is_combined=True,
        combined_class_ids=json.dumps([c.id for c in classes])
    )
    db.session.add(combined_sc); db.session.flush()

    # Verifica limite de equipes da modalidade
    if cat.is_full:
        flash(f'Limite atingido: a modalidade "{cat.name}" já tem {cat.max_teams} equipes (máx).', 'danger')
        return redirect(url_for('guest_register', tournament_id=tournament_id))

    # Verifica conflito
    conflict = check_team_conflict(t.id, cat.id, combined_sc.id)
    if conflict:
        flash(f'Já existe uma equipe na modalidade "{cat.name}" para esta combinação.', 'danger')
        return redirect(url_for('guest_register', tournament_id=tournament_id))

    # Cria a equipe
    import secrets
    guest_token = secrets.token_urlsafe(16)
    auto_name = f'{combined_sc.name} - {cat.name}'
    team = Team(name=auto_name, category_id=cat.id, school_class_id=combined_sc.id,
                guest_email=email, guest_token=guest_token)
    db.session.add(team); db.session.flush()
    db.session.add(Ranking(tournament_id=t.id, category_id=cat.id, team_id=team.id))
    db.session.commit()

    session[f'guest_team_{team.id}'] = guest_token
    session['guest_email'] = email
    session['guest_tid'] = t.id

    flash(f'Equipe inscrita! Use este código para adicionar integrantes: <strong>{guest_token}</strong>', 'success')
    return redirect(url_for('guest_team_manage', tournament_id=t.id, token=guest_token))


@app.route('/tournament/<int:tournament_id>/team/guest/<token>', methods=['GET','POST'])
def guest_team_manage(tournament_id, token):
    """Permite ao convidado editar sua equipe usando o token."""
    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access or not t.is_active: abort(403)

    team = Team.query.join(Category).filter(
        Team.guest_token == token,
        Category.tournament_id == tournament_id
    ).first()
    if not team:
        flash('Token inválido ou equipe não encontrada.', 'danger')
        return redirect(url_for('guest_enter'))

    cats = t.categories.filter_by(is_active=True).all()
    classes = t.classes.filter_by(is_active=True).all()

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        cat_id = int(request.form.get('category_id', 0))
        class_id_raw = request.form.get('class_id', '').strip()
        members = request.form.getlist('member_name[]')
        roles = request.form.getlist('member_role[]')

        if not name or not cat_id or not class_id_raw:
            flash('Preencha todos os campos.', 'danger')
            return render_template('public_tournament.html', page='team_edit', tournament=t, team=team,
                                   cats=cats, classes=classes)

        cat = Category.query.get_or_404(cat_id)
        if cat.tournament_id != t.id: abort(403)

        # Handle NEW_SERIE_X
        if class_id_raw.startswith('NEW_SERIE_'):
            series_number = int(class_id_raw.replace('NEW_SERIE_', ''))
            sc = SchoolClass.query.filter_by(
                tournament_id=t.id,
                series_number=series_number,
                letter='SERIE'
            ).first()
            if not sc:
                sc = SchoolClass(tournament_id=t.id, series_number=series_number, letter='SERIE', is_custom=True)
                db.session.add(sc); db.session.flush()
        else:
            class_id = int(class_id_raw)
            sc = SchoolClass.query.get_or_404(class_id)
            if sc.tournament_id != t.id: abort(403)

        # Verifica conflito (exceto a própria equipe)
        conflict = check_team_conflict(t.id, cat.id, sc.id, exclude_team_id=team.id)
        if conflict:
            flash(f'Conflito: já existe a equipe "{conflict.name}" na modalidade "{cat.name}" para a turma {sc.name}.', 'danger')
            return render_template('public_tournament.html', page='team_edit', tournament=t, team=team,
                                   cats=cats, classes=classes)

        team.name = name
        team.category_id = cat.id
        team.school_class_id = sc.id
        team.updated_at = datetime.now(timezone.utc)

        # Atualiza integrantes
        max_allowed = team.max_allowed
        valid_members = [(m_name.strip(), roles[i] if i < len(roles) else 'Jogador') for i, m_name in enumerate(members) if m_name.strip()]

        if len(valid_members) > max_allowed:
            flash(f'Limite de {max_allowed} integrantes por equipe excedido (modalidade: {team.category.max_team_members}). Remova alguns integrantes antes de salvar.', 'danger')
            return render_template('public_tournament.html', page='team_edit', tournament=t, team=team,
                                   cats=cats, classes=classes)

        TeamMember.query.filter_by(team_id=team.id).delete()
        db.session.flush()
        for m_name, m_role in valid_members:
            db.session.add(TeamMember(team_id=team.id, name=m_name, role=m_role))

        db.session.commit()
        flash('Equipe atualizada.', 'success')
        return redirect(url_for('guest_team_manage', tournament_id=t.id, token=token))

    return render_template('public_tournament.html', page='team_edit', tournament=t, team=team,
                           cats=cats, classes=classes)

# ============================================================
# API
# ============================================================
@app.route('/api/t/<int:tid>/teams/<int:cid>')
@login_required
@owner_or_helper
def api_teams(tournament, cid):
    cat = Category.query.get_or_404(cid)
    if cat.tournament_id != tournament.id: return jsonify([]), 403
    ts = cat.teams.filter_by(is_active=True).all()
    return jsonify([{'id':t.id,'name':t.name,'seed':t.is_seed,'pos':t.seed_position} for t in ts])

@app.route('/api/cat/<int:cid>/seed_positions')
@login_required
@owner_or_helper
def api_seed_pos(tournament, cid):
    cat = Category.query.get_or_404(cid)
    if cat.tournament_id != tournament.id: return jsonify([]), 403
    used = {s.position for s in cat.seeds.all()}
    return jsonify([p for p in range(1, cat.max_seeds+1) if p not in used])

# ============================================================
# PDF HELPER CLASS (fpdf2)
# ============================================================
class TournamentPDF(FPDF):
    def __init__(self, orientation='L', unit='mm', format='A4'):
        super().__init__(orientation, unit, format)
        self.set_auto_page_break(auto=True, margin=20)
        # Use built-in fonts (Helvetica) for better compatibility
        # DejaVu fonts may not be available on all systems

    def header(self):
        pass  # Custom headers per method

    def footer(self):
        self.set_y(-15)
        self.set_font('Helvetica', 'I', 7)
        self.set_text_color(150, 150, 150)
        self.cell(0, 10, f'TorneioPro - {datetime.now().year} - Página {self.page_no()}/{{nb}}', align='C')

    def tournament_title(self, tournament, subtitle):
        self.set_font('Helvetica', 'B', 16)
        self.set_text_color(44, 62, 80)
        self.cell(0, 10, tournament.name, align='C', new_x="LMARGIN", new_y="NEXT")
        self.set_font('Helvetica', '', 8)
        self.set_text_color(85, 85, 85)
        self.cell(0, 5, f'{subtitle}  |  Código: {tournament.access_code}  |  Gerado em {datetime.now(timezone.utc).strftime("%d/%m/%Y %H:%M")}', align='C', new_x="LMARGIN", new_y="NEXT")
        self.line(self.l_margin, self.get_y(), self.w - self.r_margin, self.get_y())
        self.ln(4)

# ============================================================
# EXPORTS (PDF / EXCEL) - ADMIN
# ============================================================
@app.route('/tournament/<int:tournament_id>/export/bracket/pdf')
@login_required
@owner_or_helper
def export_bracket_pdf(tournament):
    """Exporta a chave global para PDF (admin) usando fpdf2."""
    global_matches = tournament.global_matches.order_by(Match.round_number, Match.match_number).all()
    rounds = {}
    for m in global_matches:
        rounds.setdefault(m.round_number, []).append(m)

    pdf = TournamentPDF()
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.tournament_title(tournament, 'Chave Global do Campeonato')

    if not rounds:
        pdf.set_font('Helvetica', 'I', 10)
        pdf.set_text_color(150, 150, 150)
        pdf.cell(0, 10, 'Chave global ainda não foi gerada.', align='C')
    else:
        # Draw brackets horizontally across page
        col_width = 55
        start_x = pdf.l_margin
        start_y = pdf.get_y()
        max_rounds = len(rounds)
        total_width = max_rounds * (col_width + 5)

        # If too wide, use smaller columns
        if total_width > pdf.w - pdf.l_margin - pdf.r_margin:
            col_width = (pdf.w - pdf.l_margin - pdf.r_margin - 5 * (max_rounds - 1)) / max_rounds

        for rnum in sorted(rounds.keys()):
            matches = rounds[rnum]
            x = start_x + (rnum - 1) * (col_width + 5)
            y = start_y

            # Round header
            pdf.set_xy(x, y)
            pdf.set_font('Helvetica', 'B', 7)
            pdf.set_text_color(44, 62, 80)
            pdf.set_fill_color(230, 235, 240)
            pdf.cell(col_width, 6, f'Rodada {rnum}', align='C', fill=True, new_x="LMARGIN", new_y="NEXT")
            y = pdf.get_y()

            for m in matches:
                pdf.set_xy(x, y)
                match_h = 14
                pdf.set_draw_color(200, 200, 200)
                pdf.set_line_width(0.3)

                if m.is_finished:
                    pdf.set_fill_color(240, 248, 240)
                    pdf.rect(x, y, col_width, match_h, 'DF')
                elif m.is_bye:
                    pdf.set_fill_color(248, 249, 250)
                    pdf.rect(x, y, col_width, match_h, 'DF')
                else:
                    pdf.rect(x, y, col_width, match_h, 'D')

                # Team 1
                pdf.set_xy(x + 1, y + 1)
                pdf.set_font('Helvetica', 'B' if m.winner_id == m.team1_id else '', 6.5)
                if m.winner_id == m.team1_id:
                    pdf.set_text_color(23, 162, 74)
                else:
                    pdf.set_text_color(30, 30, 30)
                t1_name = m.team1.name if m.team1 else '-'
                t1_class = m.team1.get_display_class() if m.team1 else ''
                pdf.cell(col_width - 2, 4, t1_name[:28], new_x="LMARGIN", new_y="NEXT")
                pdf.set_x(x + 1)
                pdf.set_font('Helvetica', '', 5.5)
                pdf.set_text_color(100, 100, 100)
                pdf.cell(col_width - 2, 3, t1_class[:28])
                if m.team1_id and m.is_finished:
                    pdf.set_x(x + col_width - 12)
                    pdf.set_font('Helvetica', 'B', 7)
                    pdf.set_text_color(44, 62, 80)
                    pdf.cell(10, 3, str(m.get_score(m.team1_id)), align='R')

                # VS
                pdf.set_xy(x + 1, y + 6)
                pdf.set_font('Helvetica', 'B', 6)
                pdf.set_text_color(150, 150, 150)
                pdf.cell(col_width - 2, 3, 'vs', align='C')

                # Team 2
                pdf.set_xy(x + 1, y + 9)
                pdf.set_font('Helvetica', 'B' if m.winner_id == m.team2_id else '', 6.5)
                if m.winner_id == m.team2_id:
                    pdf.set_text_color(23, 162, 74)
                else:
                    pdf.set_text_color(30, 30, 30)
                t2_name = m.team2.name if m.team2 else 'BYE'
                t2_class = m.team2.get_display_class() if m.team2 else ''
                pdf.cell(col_width - 2, 4, t2_name[:28], new_x="LMARGIN", new_y="NEXT")
                pdf.set_x(x + 1)
                pdf.set_font('Helvetica', '', 5.5)
                pdf.set_text_color(100, 100, 100)
                pdf.cell(col_width - 2, 3, t2_class[:28])
                if m.team2_id and m.is_finished:
                    pdf.set_x(x + col_width - 12)
                    pdf.set_font('Helvetica', 'B', 7)
                    pdf.set_text_color(44, 62, 80)
                    pdf.cell(10, 3, str(m.get_score(m.team2_id)), align='R')

                # Result badge
                if m.is_finished:
                    pdf.set_xy(x + 1, y + match_h - 4)
                    pdf.set_font('Helvetica', '', 5)
                    if m.winner:
                        pdf.set_text_color(23, 162, 74)
                        pdf.cell(col_width - 2, 3, f'Vencedor: {m.winner.name[:20]}', align='R')
                    elif m.is_bye:
                        pdf.set_text_color(100, 100, 100)
                        pdf.cell(col_width - 2, 3, 'Avança automaticamente', align='R')
                    else:
                        pdf.set_text_color(212, 172, 13)
                        pdf.cell(col_width - 2, 3, 'Empate', align='R')

                y += match_h + 3

                # Check if need new page
                if y > pdf.h - 25:
                    pdf.add_page()
                    y = pdf.get_y()
                    start_y = y

    buffer = BytesIO()
    pdf.output(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = f'attachment; filename="chave_global_{tournament.access_code}.pdf"'
    return response


@app.route('/tournament/<int:tournament_id>/export/bracket/category/<int:cat_id>/pdf')
@login_required
@owner_or_helper
def export_category_bracket_pdf(tournament, cat_id):
    """Exporta a chave de uma modalidade específica para PDF (admin)."""
    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)

    matches = cat.matches.order_by(Match.round_number, Match.match_number).all()
    rounds = {}
    for m in matches:
        rounds.setdefault(m.round_number, []).append(m)

    pdf = TournamentPDF()
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.tournament_title(tournament, f'Chave: {cat.name}')

    if not rounds:
        pdf.set_font('Helvetica', 'I', 10)
        pdf.set_text_color(150, 150, 150)
        pdf.cell(0, 10, f'Chave de "{cat.name}" ainda não foi gerada.', align='C')
    else:
        col_width = 55
        start_x = pdf.l_margin
        start_y = pdf.get_y()
        max_rounds = len(rounds)
        total_width = max_rounds * (col_width + 5)

        if total_width > pdf.w - pdf.l_margin - pdf.r_margin:
            col_width = (pdf.w - pdf.l_margin - pdf.r_margin - 5 * (max_rounds - 1)) / max_rounds

        for rnum in sorted(rounds.keys()):
            matches_r = rounds[rnum]
            x = start_x + (rnum - 1) * (col_width + 5)
            y = start_y

            pdf.set_xy(x, y)
            pdf.set_font('Helvetica', 'B', 7)
            pdf.set_text_color(44, 62, 80)
            pdf.set_fill_color(230, 235, 240)
            pdf.cell(col_width, 6, f'Rodada {rnum}', align='C', fill=True, new_x="LMARGIN", new_y="NEXT")
            y = pdf.get_y()

            for m in matches_r:
                pdf.set_xy(x, y)
                match_h = 14
                pdf.set_draw_color(200, 200, 200)
                pdf.set_line_width(0.3)

                if m.is_finished:
                    pdf.set_fill_color(240, 248, 240)
                    pdf.rect(x, y, col_width, match_h, 'DF')
                elif m.is_bye:
                    pdf.set_fill_color(248, 249, 250)
                    pdf.rect(x, y, col_width, match_h, 'DF')
                else:
                    pdf.rect(x, y, col_width, match_h, 'D')

                pdf.set_xy(x + 1, y + 1)
                pdf.set_font('Helvetica', 'B' if m.winner_id == m.team1_id else '', 6.5)
                if m.winner_id == m.team1_id:
                    pdf.set_text_color(23, 162, 74)
                else:
                    pdf.set_text_color(30, 30, 30)
                t1_name = m.team1.name if m.team1 else '-'
                t1_class = m.team1.get_display_class() if m.team1 else ''
                pdf.cell(col_width - 2, 4, t1_name[:28], new_x="LMARGIN", new_y="NEXT")
                pdf.set_x(x + 1)
                pdf.set_font('Helvetica', '', 5.5)
                pdf.set_text_color(100, 100, 100)
                pdf.cell(col_width - 2, 3, t1_class[:28])
                if m.team1_id and m.is_finished:
                    pdf.set_x(x + col_width - 12)
                    pdf.set_font('Helvetica', 'B', 7)
                    pdf.set_text_color(44, 62, 80)
                    pdf.cell(10, 3, str(m.get_score(m.team1_id)), align='R')

                pdf.set_xy(x + 1, y + 6)
                pdf.set_font('Helvetica', 'B', 6)
                pdf.set_text_color(150, 150, 150)
                pdf.cell(col_width - 2, 3, 'vs', align='C')

                pdf.set_xy(x + 1, y + 9)
                pdf.set_font('Helvetica', 'B' if m.winner_id == m.team2_id else '', 6.5)
                if m.winner_id == m.team2_id:
                    pdf.set_text_color(23, 162, 74)
                else:
                    pdf.set_text_color(30, 30, 30)
                t2_name = m.team2.name if m.team2 else 'BYE'
                t2_class = m.team2.get_display_class() if m.team2 else ''
                pdf.cell(col_width - 2, 4, t2_name[:28], new_x="LMARGIN", new_y="NEXT")
                pdf.set_x(x + 1)
                pdf.set_font('Helvetica', '', 5.5)
                pdf.set_text_color(100, 100, 100)
                pdf.cell(col_width - 2, 3, t2_class[:28])
                if m.team2_id and m.is_finished:
                    pdf.set_x(x + col_width - 12)
                    pdf.set_font('Helvetica', 'B', 7)
                    pdf.set_text_color(44, 62, 80)
                    pdf.cell(10, 3, str(m.get_score(m.team2_id)), align='R')

                if m.is_finished:
                    pdf.set_xy(x + 1, y + match_h - 4)
                    pdf.set_font('Helvetica', '', 5)
                    if m.winner:
                        pdf.set_text_color(23, 162, 74)
                        pdf.cell(col_width - 2, 3, f'Vencedor: {m.winner.name[:20]}', align='R')
                    elif m.is_bye:
                        pdf.set_text_color(100, 100, 100)
                        pdf.cell(col_width - 2, 3, 'Avança automaticamente', align='R')
                    else:
                        pdf.set_text_color(212, 172, 13)
                        pdf.cell(col_width - 2, 3, 'Empate', align='R')

                y += match_h + 3

                if y > pdf.h - 25:
                    pdf.add_page()
                    y = pdf.get_y()
                    start_y = y

    buffer = BytesIO()
    pdf.output(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = f'attachment; filename="chave_{cat.name}_{tournament.access_code}.pdf"'
    return response


@app.route('/tournament/<int:tournament_id>/export/ranking/pdf')
@login_required
@owner_or_helper
def export_ranking_pdf(tournament):
    """Exporta o ranking global para PDF (admin) usando fpdf2."""
    ranks = tournament.global_rankings.order_by(Ranking.position).all()

    pdf = TournamentPDF()
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.tournament_title(tournament, 'Ranking Global do Campeonato')

    if not ranks:
        pdf.set_font('Helvetica', 'I', 10)
        pdf.set_text_color(150, 150, 150)
        pdf.cell(0, 10, 'Ranking global ainda não disponível.', align='C')
    else:
        # Table header
        col_widths = [12, 45, 35, 30, 14, 10, 10, 10, 10, 12, 12, 12, 20]
        headers = ['Pos.', 'Equipe', 'Modalidade', 'Turma', 'Pts', 'J', 'V', 'E', 'D', 'GP', 'GC', 'SG', 'Desc.']

        pdf.set_font('Helvetica', 'B', 6.5)
        pdf.set_fill_color(44, 62, 80)
        pdf.set_text_color(255, 255, 255)
        for i, h in enumerate(headers):
            pdf.cell(col_widths[i], 6, h, border=1, align='C', fill=True)
        pdf.ln()

        # Data rows
        pdf.set_font('Helvetica', '', 6)
        fill = False
        for r in ranks:
            if pdf.get_y() > pdf.h - 20:
                pdf.add_page()
                # Reprint header
                pdf.set_font('Helvetica', 'B', 6.5)
                pdf.set_fill_color(44, 62, 80)
                pdf.set_text_color(255, 255, 255)
                for i, h in enumerate(headers):
                    pdf.cell(col_widths[i], 6, h, border=1, align='C', fill=True)
                pdf.ln()
                pdf.set_font('Helvetica', '', 6)
                fill = False

            if fill:
                pdf.set_fill_color(248, 249, 250)
            else:
                pdf.set_fill_color(255, 255, 255)

            # Highlight top 3
            if r.position == 1:
                pdf.set_fill_color(255, 243, 205)
            elif r.position == 2:
                pdf.set_fill_color(226, 227, 229)
            elif r.position == 3:
                pdf.set_fill_color(245, 230, 204)

            pdf.set_text_color(30, 30, 30)
            if r.team.disqualified:
                pdf.set_text_color(192, 57, 43)

            data = [
                str(r.position or '-'),
                r.team.name[:22],
                r.team.category.name[:16],
                r.team.get_display_class()[:14],
                str(r.points),
                str(r.matches_played),
                str(r.wins),
                str(r.draws),
                str(r.losses),
                str(r.goals_for),
                str(r.goals_against),
                str(r.goal_difference),
                'Sim' if r.team.disqualified else 'Não'
            ]

            for i, val in enumerate(data):
                align = 'C' if i != 1 else 'L'
                pdf.cell(col_widths[i], 5, val, border=1, align=align, fill=True)
            pdf.ln()
            fill = not fill

    buffer = BytesIO()
    pdf.output(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = f'attachment; filename="ranking_global_{tournament.access_code}.pdf"'
    return response


@app.route('/tournament/<int:tournament_id>/export/ranking/excel')
@login_required
@owner_or_helper
def export_ranking_excel(tournament):
    """Exporta o ranking global para Excel (.xlsx) (admin)."""
    ranks = tournament.global_rankings.order_by(Ranking.position).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Ranking Global"

    # Estilos
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # Cabeçalho do torneio
    ws.merge_cells('A1:N1')
    ws['A1'] = f"{tournament.name} - Ranking Geral"
    ws['A1'].font = Font(bold=True, size=14, color="2C3E50")
    ws['A1'].alignment = Alignment(horizontal="center")

    ws.merge_cells('A2:N2')
    ws['A2'] = f"Código: {tournament.access_code} | Gerado em: {datetime.now(timezone.utc).strftime('%d/%m/%Y %H:%M')}"
    ws['A2'].font = Font(size=10, color="666666")
    ws['A2'].alignment = Alignment(horizontal="center")

    # Cabeçalhos da tabela
    headers = ['Pos.', 'Equipe', 'Modalidade', 'Turma', 'Pts', 'J', 'V', 'E', 'D', 'GP', 'GC', 'SG', 'Desclassificada']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    # Dados
    for row_idx, r in enumerate(ranks, 5):
        data = [
            r.position or '-',
            r.team.name,
            r.team.category.name,
            r.team.get_display_class(),
            r.points,
            r.matches_played,
            r.wins,
            r.draws,
            r.losses,
            r.goals_for,
            r.goals_against,
            r.goal_difference,
            'Sim' if r.team.disqualified else 'Não'
        ]
        for col_idx, value in enumerate(data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = cell_alignment
            cell.border = thin_border

    # Ajusta largura das colunas
    column_widths = [6, 30, 20, 20, 6, 5, 5, 5, 5, 6, 6, 6, 14]
    for i, width in enumerate(column_widths, 1):
        ws.column_dimensions[ws.cell(row=4, column=i).column_letter].width = width

    # Salva em buffer
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename="ranking_global_{tournament.access_code}.xlsx"'
    return response


@app.route('/tournament/<int:tournament_id>/export/ranking/category/<int:cat_id>/excel')
@login_required
@owner_or_helper
def export_category_ranking_excel(tournament, cat_id):
    """Exporta o ranking de uma modalidade específica para Excel (admin)."""
    cat = Category.query.get_or_404(cat_id)
    if cat.tournament_id != tournament.id: abort(403)

    ranks = cat.rankings.order_by(Ranking.position).all()

    wb = Workbook()
    ws = wb.active
    ws.title = f"Ranking {cat.name[:30]}"

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    ws.merge_cells('A1:L1')
    ws['A1'] = f"{tournament.name} - Ranking {cat.name}"
    ws['A1'].font = Font(bold=True, size=14, color="2C3E50")
    ws['A1'].alignment = Alignment(horizontal="center")

    ws.merge_cells('A2:L2')
    ws['A2'] = f"Código: {tournament.access_code} | Gerado em: {datetime.now(timezone.utc).strftime('%d/%m/%Y %H:%M')}"
    ws['A2'].font = Font(size=10, color="666666")
    ws['A2'].alignment = Alignment(horizontal="center")

    headers = ['Pos.', 'Equipe', 'Turma', 'Pts', 'J', 'V', 'E', 'D', 'GP', 'GC', 'SG', 'Desclassificada']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    for row_idx, r in enumerate(ranks, 5):
        data = [
            r.position or '-',
            r.team.name,
            r.team.get_display_class(),
            r.points,
            r.matches_played,
            r.wins,
            r.draws,
            r.losses,
            r.goals_for,
            r.goals_against,
            r.goal_difference,
            'Sim' if r.team.disqualified else 'Não'
        ]
        for col_idx, value in enumerate(data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = cell_alignment
            cell.border = thin_border

    column_widths = [6, 30, 20, 6, 5, 5, 5, 5, 6, 6, 6, 14]
    for i, width in enumerate(column_widths, 1):
        ws.column_dimensions[ws.cell(row=4, column=i).column_letter].width = width

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename="ranking_{cat.name}_{tournament.access_code}.xlsx"'
    return response


# ============================================================
# EXPORTS (PDF / EXCEL) - PUBLIC (sem login)
# ============================================================
@app.route('/tournament/<int:tournament_id>/public/export/bracket/pdf')
def public_export_bracket_pdf(tournament_id):
    """Exporta a chave global para PDF (público)."""
    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access and not t.is_finished: abort(403)

    global_matches = t.global_matches.order_by(Match.round_number, Match.match_number).all()
    rounds = {}
    for m in global_matches:
        rounds.setdefault(m.round_number, []).append(m)

    pdf = TournamentPDF()
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.tournament_title(t, 'Chave Global do Campeonato')

    if not rounds:
        pdf.set_font('Helvetica', 'I', 10)
        pdf.set_text_color(150, 150, 150)
        pdf.cell(0, 10, 'Chave global ainda não foi gerada.', align='C')
    else:
        col_width = 55
        start_x = pdf.l_margin
        start_y = pdf.get_y()
        max_rounds = len(rounds)
        total_width = max_rounds * (col_width + 5)

        if total_width > pdf.w - pdf.l_margin - pdf.r_margin:
            col_width = (pdf.w - pdf.l_margin - pdf.r_margin - 5 * (max_rounds - 1)) / max_rounds

        for rnum in sorted(rounds.keys()):
            matches = rounds[rnum]
            x = start_x + (rnum - 1) * (col_width + 5)
            y = start_y

            pdf.set_xy(x, y)
            pdf.set_font('Helvetica', 'B', 7)
            pdf.set_text_color(44, 62, 80)
            pdf.set_fill_color(230, 235, 240)
            pdf.cell(col_width, 6, f'Rodada {rnum}', align='C', fill=True, new_x="LMARGIN", new_y="NEXT")
            y = pdf.get_y()

            for m in matches:
                pdf.set_xy(x, y)
                match_h = 14
                pdf.set_draw_color(200, 200, 200)
                pdf.set_line_width(0.3)

                if m.is_finished:
                    pdf.set_fill_color(240, 248, 240)
                    pdf.rect(x, y, col_width, match_h, 'DF')
                elif m.is_bye:
                    pdf.set_fill_color(248, 249, 250)
                    pdf.rect(x, y, col_width, match_h, 'DF')
                else:
                    pdf.rect(x, y, col_width, match_h, 'D')

                pdf.set_xy(x + 1, y + 1)
                pdf.set_font('Helvetica', 'B' if m.winner_id == m.team1_id else '', 6.5)
                if m.winner_id == m.team1_id:
                    pdf.set_text_color(23, 162, 74)
                else:
                    pdf.set_text_color(30, 30, 30)
                t1_name = m.team1.name if m.team1 else '-'
                t1_class = m.team1.get_display_class() if m.team1 else ''
                pdf.cell(col_width - 2, 4, t1_name[:28], new_x="LMARGIN", new_y="NEXT")
                pdf.set_x(x + 1)
                pdf.set_font('Helvetica', '', 5.5)
                pdf.set_text_color(100, 100, 100)
                pdf.cell(col_width - 2, 3, t1_class[:28])
                if m.team1_id and m.is_finished:
                    pdf.set_x(x + col_width - 12)
                    pdf.set_font('Helvetica', 'B', 7)
                    pdf.set_text_color(44, 62, 80)
                    pdf.cell(10, 3, str(m.get_score(m.team1_id)), align='R')

                pdf.set_xy(x + 1, y + 6)
                pdf.set_font('Helvetica', 'B', 6)
                pdf.set_text_color(150, 150, 150)
                pdf.cell(col_width - 2, 3, 'vs', align='C')

                pdf.set_xy(x + 1, y + 9)
                pdf.set_font('Helvetica', 'B' if m.winner_id == m.team2_id else '', 6.5)
                if m.winner_id == m.team2_id:
                    pdf.set_text_color(23, 162, 74)
                else:
                    pdf.set_text_color(30, 30, 30)
                t2_name = m.team2.name if m.team2 else 'BYE'
                t2_class = m.team2.get_display_class() if m.team2 else ''
                pdf.cell(col_width - 2, 4, t2_name[:28], new_x="LMARGIN", new_y="NEXT")
                pdf.set_x(x + 1)
                pdf.set_font('Helvetica', '', 5.5)
                pdf.set_text_color(100, 100, 100)
                pdf.cell(col_width - 2, 3, t2_class[:28])
                if m.team2_id and m.is_finished:
                    pdf.set_x(x + col_width - 12)
                    pdf.set_font('Helvetica', 'B', 7)
                    pdf.set_text_color(44, 62, 80)
                    pdf.cell(10, 3, str(m.get_score(m.team2_id)), align='R')

                if m.is_finished:
                    pdf.set_xy(x + 1, y + match_h - 4)
                    pdf.set_font('Helvetica', '', 5)
                    if m.winner:
                        pdf.set_text_color(23, 162, 74)
                        pdf.cell(col_width - 2, 3, f'Vencedor: {m.winner.name[:20]}', align='R')
                    elif m.is_bye:
                        pdf.set_text_color(100, 100, 100)
                        pdf.cell(col_width - 2, 3, 'Avança automaticamente', align='R')
                    else:
                        pdf.set_text_color(212, 172, 13)
                        pdf.cell(col_width - 2, 3, 'Empate', align='R')

                y += match_h + 3

                if y > pdf.h - 25:
                    pdf.add_page()
                    y = pdf.get_y()
                    start_y = y

    buffer = BytesIO()
    pdf.output(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = f'attachment; filename="chave_global_{t.access_code}.pdf"'
    return response


@app.route('/tournament/<int:tournament_id>/public/export/ranking/pdf')
def public_export_ranking_pdf(tournament_id):
    """Exporta o ranking global para PDF (público)."""
    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access and not t.is_finished: abort(403)

    ranks = t.global_rankings.order_by(Ranking.position).all()

    pdf = TournamentPDF()
    pdf.alias_nb_pages()
    pdf.add_page()
    pdf.tournament_title(t, 'Ranking Global do Campeonato')

    if not ranks:
        pdf.set_font('Helvetica', 'I', 10)
        pdf.set_text_color(150, 150, 150)
        pdf.cell(0, 10, 'Ranking global ainda não disponível.', align='C')
    else:
        col_widths = [12, 45, 35, 30, 14, 10, 10, 10, 10, 12, 12, 12, 20]
        headers = ['Pos.', 'Equipe', 'Modalidade', 'Turma', 'Pts', 'J', 'V', 'E', 'D', 'GP', 'GC', 'SG', 'Desc.']

        pdf.set_font('Helvetica', 'B', 6.5)
        pdf.set_fill_color(44, 62, 80)
        pdf.set_text_color(255, 255, 255)
        for i, h in enumerate(headers):
            pdf.cell(col_widths[i], 6, h, border=1, align='C', fill=True)
        pdf.ln()

        pdf.set_font('Helvetica', '', 6)
        fill = False
        for r in ranks:
            if pdf.get_y() > pdf.h - 20:
                pdf.add_page()
                pdf.set_font('Helvetica', 'B', 6.5)
                pdf.set_fill_color(44, 62, 80)
                pdf.set_text_color(255, 255, 255)
                for i, h in enumerate(headers):
                    pdf.cell(col_widths[i], 6, h, border=1, align='C', fill=True)
                pdf.ln()
                pdf.set_font('Helvetica', '', 6)
                fill = False

            if fill:
                pdf.set_fill_color(248, 249, 250)
            else:
                pdf.set_fill_color(255, 255, 255)

            if r.position == 1:
                pdf.set_fill_color(255, 243, 205)
            elif r.position == 2:
                pdf.set_fill_color(226, 227, 229)
            elif r.position == 3:
                pdf.set_fill_color(245, 230, 204)

            pdf.set_text_color(30, 30, 30)
            if r.team.disqualified:
                pdf.set_text_color(192, 57, 43)

            data = [
                str(r.position or '-'),
                r.team.name[:22],
                r.team.category.name[:16],
                r.team.get_display_class()[:14],
                str(r.points),
                str(r.matches_played),
                str(r.wins),
                str(r.draws),
                str(r.losses),
                str(r.goals_for),
                str(r.goals_against),
                str(r.goal_difference),
                'Sim' if r.team.disqualified else 'Não'
            ]

            for i, val in enumerate(data):
                align = 'C' if i != 1 else 'L'
                pdf.cell(col_widths[i], 5, val, border=1, align=align, fill=True)
            pdf.ln()
            fill = not fill

    buffer = BytesIO()
    pdf.output(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/pdf'
    response.headers['Content-Disposition'] = f'attachment; filename="ranking_global_{t.access_code}.pdf"'
    return response


@app.route('/tournament/<int:tournament_id>/public/export/ranking/excel')
def public_export_ranking_excel(tournament_id):
    """Exporta o ranking global para Excel (público)."""
    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access and not t.is_finished: abort(403)

    ranks = t.global_rankings.order_by(Ranking.position).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Ranking Global"

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    ws.merge_cells('A1:N1')
    ws['A1'] = f"{t.name} - Ranking Geral"
    ws['A1'].font = Font(bold=True, size=14, color="2C3E50")
    ws['A1'].alignment = Alignment(horizontal="center")

    ws.merge_cells('A2:N2')
    ws['A2'] = f"Código: {t.access_code} | Gerado em: {datetime.now(timezone.utc).strftime('%d/%m/%Y %H:%M')}"
    ws['A2'].font = Font(size=10, color="666666")
    ws['A2'].alignment = Alignment(horizontal="center")

    headers = ['Pos.', 'Equipe', 'Modalidade', 'Turma', 'Pts', 'J', 'V', 'E', 'D', 'GP', 'GC', 'SG', 'Desclassificada']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    for row_idx, r in enumerate(ranks, 5):
        data = [
            r.position or '-',
            r.team.name,
            r.team.category.name,
            r.team.get_display_class(),
            r.points,
            r.matches_played,
            r.wins,
            r.draws,
            r.losses,
            r.goals_for,
            r.goals_against,
            r.goal_difference,
            'Sim' if r.team.disqualified else 'Não'
        ]
        for col_idx, value in enumerate(data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.alignment = cell_alignment
            cell.border = thin_border

    column_widths = [6, 30, 20, 20, 6, 5, 5, 5, 5, 6, 6, 6, 14]
    for i, width in enumerate(column_widths, 1):
        ws.column_dimensions[ws.cell(row=4, column=i).column_letter].width = width

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    response = make_response(buffer.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename="ranking_global_{t.access_code}.xlsx"'
    return response


# ============================================================
# PUBLIC SCORE SUBMISSION (for bracket auto-advance)
# ============================================================
@app.route('/tournament/<int:tournament_id>/public/match/<int:mid>/score', methods=['POST'])
def public_update_score(tournament_id):
    """Permite que participantes atualizem o placar publicamente (para auto-avanço na chave)."""
    t = Tournament.query.get_or_404(tournament_id)
    if not t.allow_guest_access and not t.is_finished: abort(403)
    # Verificar se o usuário está na sessão do torneio
    if session.get('guest_tid') != tournament_id: abort(403)

    m = Match.query.get_or_404(mid)
    if m.tournament_id != tournament_id: abort(403)

    s1 = request.form.get('score1', type=int)
    s2 = request.form.get('score2', type=int)
    if s1 is not None and m.team1_id: m.set_score(m.team1_id, s1, None)
    if s2 is not None and m.team2_id: m.set_score(m.team2_id, s2, None)

    # Auto-avançar o vencedor para a próxima rodada
    if m.is_finished and m.winner_id:
        if m.category_id is None:
            advance_global_winner(m, m.winner)
            recalc_global_ranking(t)
        else:
            advance_winner(m, m.winner)
            recalc_all(m.category)
            # Atualiza ranking global somando pontos de todas as modalidades
            recalc_global_ranking(t)

    return jsonify({'success': True, 'message': 'Placar atualizado com sucesso.'})


# ============================================================
# ERRORS
# ============================================================
@app.errorhandler(403)
def e403(e): return render_template('base.html', page='error', code=403, msg='Acesso negado'), 403

@app.errorhandler(404)
def e404(e): return render_template('base.html', page='error', code=404, msg='Não encontrado'), 404

@app.errorhandler(500)
def e500(e): db.session.rollback(); return render_template('base.html', page='error', code=500, msg='Erro interno'), 500

# ============================================================
# BRACKET LOGIC
# ============================================================
def gen_global_bracket_teams(tournament):
    """Gera a lista de times ordenada para o chaveamento global.
    4 Cabeças de chave globais (posições 1,2,3,4) = líderes de bloco.
    Não se enfrentam na primeira fase - ficam em quadrantes separados.
    Retorna lista com times e None para BYEs, sem duplicatas."""
    teams = tournament.all_teams

    # 4 seeds globais (posições 1, 2, 3, 4) - podem ter team_id ou school_class_id
    seed_objs = Seed.query.filter_by(
        tournament_id=tournament.id, category_id=None
    ).order_by(Seed.position).all()

    seeds = {}
    seeded_team_ids = set()
    for s in seed_objs:
        team = None
        if s.team_id:
            team = s.team
        elif s.school_class_id:
            sc = s.school_class
            if sc and sc.letter == 'SERIE':
                # "Série toda" - busca qualquer time ativo dessa série
                class_ids = [c.id for c in tournament.classes if c.series_number == sc.series_number and c.letter != 'SERIE']
                team = Team.query.join(Category).filter(
                    Category.tournament_id == tournament.id,
                    Team.school_class_id.in_(class_ids) if class_ids else False,
                    Team.is_active == True,
                    Team.disqualified == False
                ).first()
            else:
                # Turma específica
                team = Team.query.join(Category).filter(
                    Category.tournament_id == tournament.id,
                    Team.school_class_id == s.school_class_id,
                    Team.is_active == True,
                    Team.disqualified == False
                ).first()
        if team:
            seeds[s.position] = team
            seeded_team_ids.add(team.id)

    # Teams que NÃO são seeds
    non_seeds = [t for t in teams if t.id not in seeded_team_ids]
    random.shuffle(non_seeds)

    total = len(teams)
    size = 1
    while size < total: size *= 2

    # Posições padrão do bracket para 4 seeds (padrão competição)
    # 1 = topo, 2 = meio-baixo, 3 = 1/4, 4 = 3/4
    pos_map = {1: 0, 2: size//2, 3: size//4, 4: 3*size//4}
    final = [None] * size

    # Coloca os 4 seeds nas posições corretas (líderes de bloco)
    for p in [1, 2, 3, 4]:
        team = seeds.get(p)
        if team:
            idx = pos_map.get(p, 0)
            if idx < size:
                final[idx] = team

    # Preenche os espaços vazios com non-seeds
    ni = 0
    for i in range(size):
        if final[i] is None:
            final[i] = non_seeds[ni] if ni < len(non_seeds) else None
            ni += 1

    # Verifica duplicatas
    seen = set()
    for i, t in enumerate(final):
        if t and t.id in seen:
            final[i] = None
        elif t:
            seen.add(t.id)

    return final, size

def create_global_matches(tournament, teams, size):
    """Cria as partidas do chaveamento global, pulando BYE vs BYE."""
    Match.query.filter_by(tournament_id=tournament.id, category_id=None).delete()
    round_num = 1
    current = teams[:]
    mnum = 1
    while len(current) > 1:
        nxt = []
        for i in range(0, len(current), 2):
            t1 = current[i] if i < len(current) else None
            t2 = current[i+1] if i+1 < len(current) else None

            # Pula se ambos são None (BYE vs BYE inválido)
            if t1 is None and t2 is None:
                continue

            bye = t2 is None
            w = t1 if bye else None
            m = Match(tournament_id=tournament.id, category_id=None,
                      round_number=round_num, match_number=mnum,
                      team1_id=t1.id if t1 else None, team2_id=t2.id if t2 else None,
                      winner_id=w.id if w else None, is_finished=bye, is_bye=bye)
            db.session.add(m)
            nxt.append(w if bye else None)
            mnum += 1
        current = nxt
        round_num += 1
        mnum = 1
    tournament.brackets_generated_at = datetime.now(timezone.utc)
    db.session.commit()

def clear_global_brackets(tournament):
    Match.query.filter_by(tournament_id=tournament.id, category_id=None).delete()
    tournament.brackets_generated_at = None
    db.session.commit()

def advance_global_winner(m, winner):
    nr = m.round_number + 1
    nm = (m.match_number + 1) // 2
    nmatch = Match.query.filter_by(tournament_id=m.tournament_id, category_id=None, round_number=nr, match_number=nm).first()
    if nmatch:
        if m.match_number % 2 == 1:
            nmatch.team1_id = winner.id
        else:
            nmatch.team2_id = winner.id
        if nmatch.team1_id and nmatch.team2_id:
            nmatch.is_finished = False
            nmatch.is_bye = False
            nmatch.winner_id = None
        db.session.commit()

def get_opponent_id(m, team_id):
    """Retorna o ID do adversário em uma partida, ou None se for BYE."""
    if m.team1_id == team_id: return m.team2_id
    if m.team2_id == team_id: return m.team1_id
    return None

def recalc_global_ranking(tournament):
    """
    Recalcula o ranking global somando pontos de TODAS as modalidades (categorias).
    A equipe com mais pontos totais em todas as modalidades vence o torneio.
    """
    # Zera o ranking global
    for r in tournament.global_rankings:
        r.points = r.wins = r.draws = r.losses = r.goals_for = r.goals_against = r.goal_difference = r.matches_played = 0

    # Para cada equipe, soma os stats de todas as categorias
    # Agrupa rankings por equipe
    team_stats = defaultdict(lambda: {
        'points': 0, 'wins': 0, 'draws': 0, 'losses': 0,
        'goals_for': 0, 'goals_against': 0, 'matches_played': 0
    })

    # Soma rankings de todas as categorias (exceto global)
    cat_rankings = Ranking.query.filter(Ranking.tournament_id == tournament.id, Ranking.category_id != None).all()
    for cr in cat_rankings:
        if not cr.team or not cr.team.is_active:
            continue
        ts = team_stats[cr.team_id]
        ts['points'] += cr.points
        ts['wins'] += cr.wins
        ts['draws'] += cr.draws
        ts['losses'] += cr.losses
        ts['goals_for'] += cr.goals_for
        ts['goals_against'] += cr.goals_against
        ts['matches_played'] += cr.matches_played

    # Atualiza o ranking global com os totais somados
    for gr in tournament.global_rankings:
        if not gr.team or not gr.team.is_active:
            continue
        ts = team_stats.get(gr.team_id)
        if ts:
            gr.points = ts['points']
            gr.wins = ts['wins']
            gr.draws = ts['draws']
            gr.losses = ts['losses']
            gr.goals_for = ts['goals_for']
            gr.goals_against = ts['goals_against']
            gr.matches_played = ts['matches_played']
            gr.goal_difference = ts['goals_for'] - ts['goals_against']

    # Ordena e atribui posições (equipes ativas, incluindo desclassificadas)
    # Desclassificadas vão para o final sem posição
    ranked = sorted(
        [r for r in tournament.global_rankings if r.team and r.team.is_active],
        key=lambda x: (
            1 if x.team and x.team.disqualified else 0,  # desclassificadas por último
            -x.points, -x.goal_difference, -x.goals_for
        )
    )
    pos = 1
    for r in ranked:
        if r.team and r.team.disqualified:
            r.position = None
        else:
            r.position = pos
            pos += 1

    db.session.commit()

# Category bracket logic (legacy, kept for reference)
def gen_bracket_teams(cat):
    """Gera a lista de times ordenada para o chaveamento da categoria.
    Retorna lista com times e None para BYEs, sem duplicatas."""
    teams = list(cat.teams.filter_by(is_active=True, disqualified=False).all())
    seeds = {s.position: s.team for s in cat.seeds.order_by(Seed.position).all()}
    non_seeds = [t for t in teams if t not in seeds.values()]
    random.shuffle(non_seeds)
    total = len(teams)
    size = 1
    while size < total: size *= 2
    pos_map = {1:0, 2:size//2, 3:size//4, 4:3*size//4}
    final = [None]*size
    for p, team in seeds.items():
        idx = pos_map.get(p, 0)
        if idx < size:
            final[idx] = team
    ni = 0
    for i in range(size):
        if final[i] is None:
            final[i] = non_seeds[ni] if ni < len(non_seeds) else None
            ni += 1
    # Verifica duplicatas
    seen = set()
    for i, t in enumerate(final):
        if t and t.id in seen:
            final[i] = None
        elif t:
            seen.add(t.id)
    return final, size

def create_matches(cat, teams, size):
    """Cria as partidas do chaveamento da categoria, pulando BYE vs BYE."""
    Match.query.filter_by(category_id=cat.id).delete()
    round_num = 1
    current = teams[:]
    mnum = 1
    while len(current) > 1:
        nxt = []
        for i in range(0, len(current), 2):
            t1 = current[i] if i < len(current) else None
            t2 = current[i+1] if i+1 < len(current) else None

            # Pula se ambos são None (BYE vs BYE inválido)
            if t1 is None and t2 is None:
                continue

            bye = t2 is None
            w = t1 if bye else None
            m = Match(tournament_id=cat.tournament_id, category_id=cat.id,
                      round_number=round_num, match_number=mnum,
                      team1_id=t1.id if t1 else None, team2_id=t2.id if t2 else None,
                      winner_id=w.id if w else None, is_finished=bye, is_bye=bye)
            db.session.add(m)
            nxt.append(w if bye else None)
            mnum += 1
        current = nxt
        round_num += 1
        mnum = 1
    cat.brackets_generated = True
    cat.brackets_generated_at = datetime.now(timezone.utc)
    cat.tournament.brackets_generated_at = datetime.now(timezone.utc)
    db.session.commit()

def clear_brackets(cat):
    Match.query.filter_by(category_id=cat.id).delete()
    cat.brackets_generated = False
    cat.brackets_generated_at = None
    other = Category.query.filter(Category.tournament_id==cat.tournament_id, Category.brackets_generated==True, Category.id!=cat.id).first()
    if not other: cat.tournament.brackets_generated_at = None
    db.session.commit()

def advance_winner(m, winner):
    nr = m.round_number + 1
    nm = (m.match_number + 1)//2
    nmatch = Match.query.filter_by(category_id=m.category_id, round_number=nr, match_number=nm).first()
    if nmatch:
        if m.match_number % 2 == 1: nmatch.team1_id = winner.id
        else: nmatch.team2_id = winner.id
        if nmatch.team1_id and nmatch.team2_id:
            nmatch.is_finished = False; nmatch.is_bye = False; nmatch.winner_id = None
        db.session.commit()

def recalc_all(cat):
    for r in cat.rankings: r.recalc()

# ============================================================
# INIT
# ============================================================
with app.app_context():
    db.create_all()
    if not User.query.filter_by(is_super_admin=True).first():
        u = User(username='admin', email='admin@local', full_name='Admin', is_super_admin=True)
        u.set_password('admin123')
        db.session.add(u)
        db.session.commit()
        print('⚠️ Super admin: admin / admin123 - ALTERE!')

if __name__ == '__main__':
    debug = os.environ.get('FLASK_DEBUG', 'True').lower() == 'true'
    app.run(host='0.0.0.0', port=5000, debug=debug)