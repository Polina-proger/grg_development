from __future__ import annotations

import os
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from functools import wraps
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import urlopen

from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    session,
    url_for,
)
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func
from sqlalchemy.orm import relationship
from werkzeug.security import check_password_hash, generate_password_hash


db = SQLAlchemy()


class User(db.Model):
    __tablename__ = "users"

    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    registered_date = db.Column("date", db.Date, nullable=False, default=date.today)
    operations = relationship(
        "Operation",
        back_populates="user",
        cascade="all, delete-orphan",
    )


class Operation(db.Model):
    __tablename__ = "operations"

    id = db.Column(db.Integer, primary_key=True)
    operation_date = db.Column("date", db.Date, nullable=False)
    amount = db.Column("sum", db.Numeric(12, 2), nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey("users.id"), nullable=False)
    type_operation = db.Column(db.String(10), nullable=False)
    user = relationship("User", back_populates="operations")


def create_app(test_config: dict | None = None) -> Flask:
    app = Flask(__name__)
    app.config.update(
        SECRET_KEY=os.getenv("SECRET_KEY", "dev-secret-key"),
        SQLALCHEMY_DATABASE_URI=os.getenv(
            "DATABASE_URL",
            "postgresql+psycopg://postgres:postgres@localhost:5432/finance_db",
        ),
        SQLALCHEMY_TRACK_MODIFICATIONS=False,
        RATE_SERVICE_URL=os.getenv("RATE_SERVICE_URL", "http://127.0.0.1:5001/rate"),
    )

    if test_config:
        app.config.update(test_config)

    db.init_app(app)

    @app.cli.command("init-db")
    def init_db_command() -> None:
        with app.app_context():
            db.create_all()
        print("Database initialized.")

    def wants_json() -> bool:
        if request.is_json:
            return True
        best = request.accept_mimetypes.best_match(["application/json", "text/html"])
        return best == "application/json" and (
            request.accept_mimetypes[best]
            >= request.accept_mimetypes["text/html"]
        )

    def json_error(message: str, status_code: int):
        return jsonify({"message": message}), status_code

    def get_payload():
        if request.is_json:
            return request.get_json(silent=True) or {}
        return request.form

    def get_current_user() -> User | None:
        user_id = session.get("user_id")
        if not user_id:
            return None
        return db.session.get(User, user_id)

    def login_required(view):
        @wraps(view)
        def wrapped_view(*args, **kwargs):
            user = get_current_user()
            if user is None:
                if wants_json():
                    return json_error("AUTH REQUIRED", 401)
                flash("Сначала войдите в систему.", "error")
                return redirect(url_for("login"))
            return view(*args, **kwargs)

        return wrapped_view

    def parse_decimal(raw_value: str) -> Decimal:
        normalized = str(raw_value).replace(",", ".").strip()
        return Decimal(normalized)

    def normalize_operation_type(raw_value: str) -> str | None:
        mapping = {
            "INCOME": "INCOME",
            "ДОХОД": "INCOME",
            "EXPENSE": "EXPENSE",
            "РАСХОД": "EXPENSE",
        }
        return mapping.get(str(raw_value).strip().upper())

    def operation_type_label(value: str) -> str:
        return {
            "INCOME": "Доход",
            "EXPENSE": "Расход",
        }.get(value, value)

    def serialize_operation(operation: Operation, currency: str, rate: Decimal) -> dict:
        converted_amount = (Decimal(operation.amount) / rate).quantize(Decimal("0.01"))
        return {
            "id": operation.id,
            "date": operation.operation_date.isoformat(),
            "amount": float(converted_amount),
            "currency": currency,
            "type_operation": operation.type_operation,
            "type_label": operation_type_label(operation.type_operation),
        }

    def get_rate(currency: str) -> Decimal:
        if currency == "RUB":
            return Decimal("1")

        try:
            query = urlencode({"currency": currency})
            url = f"{app.config['RATE_SERVICE_URL']}?{query}"
            with urlopen(url, timeout=5) as response:
                if response.status != 200:
                    raise ValueError("Сервис курсов вернул ошибку.")
                data = response.read().decode("utf-8")
        except (HTTPError, URLError, TimeoutError):
            raise ValueError("Не удалось получить курс валюты.")

        try:
            import json

            payload = json.loads(data)
        except ValueError:
            raise ValueError("Сервис курсов вернул некорректный ответ.")

        if "rate" not in payload:
            raise ValueError("Сервис курсов вернул некорректный ответ.")

        return Decimal(str(payload["rate"]))

    @app.route("/")
    def index():
        return render_template("index.html", user=get_current_user())

    @app.route("/reg", methods=["GET", "POST"])
    def register():
        if request.method == "GET":
            return render_template("register.html")

        payload = get_payload()
        login = str(payload.get("login", "")).strip()
        password = str(payload.get("password", "")).strip()

        if not login or not password:
            if wants_json():
                return json_error("LOGIN AND PASSWORD ARE REQUIRED", 400)
            flash("Укажите логин и пароль.", "error")
            return redirect(url_for("register"))

        if User.query.filter_by(name=login).first():
            if wants_json():
                return json_error("USER ALREADY EXISTS", 400)
            flash("Пользователь с таким логином уже существует.", "error")
            return redirect(url_for("register"))

        user = User(
            name=login,
            password_hash=generate_password_hash(
                password,
                method="pbkdf2:sha256",
            ),
            registered_date=date.today(),
        )
        db.session.add(user)
        db.session.commit()

        if wants_json():
            return (
                jsonify(
                    {
                        "message": "USER REGISTERED",
                        "user": {
                            "id": user.id,
                            "login": user.name,
                            "date": user.registered_date.isoformat(),
                        },
                    }
                ),
                200,
            )

        flash("Регистрация прошла успешно. Теперь войдите в систему.", "success")
        return redirect(url_for("login"))

    @app.route("/login", methods=["GET", "POST"])
    def login():
        if request.method == "GET":
            return render_template("login.html")

        payload = get_payload()
        login = str(payload.get("login", "")).strip()
        password = str(payload.get("password", "")).strip()
        user = User.query.filter_by(name=login).first()

        if user is None or not check_password_hash(user.password_hash, password):
            if wants_json():
                return json_error("INVALID CREDENTIALS", 401)
            flash("Неверный логин или пароль.", "error")
            return redirect(url_for("login"))

        session["user_id"] = user.id

        if wants_json():
            return jsonify({"message": "LOGIN SUCCESS", "user_id": user.id}), 200

        flash("Вы вошли в систему.", "success")
        return redirect(url_for("operations"))

    @app.route("/logout", methods=["POST"])
    @login_required
    def logout():
        session.clear()
        if wants_json():
            return jsonify({"message": "LOGOUT SUCCESS"}), 200
        flash("Вы вышли из системы.", "success")
        return redirect(url_for("index"))

    @app.route("/add_operation", methods=["GET", "POST"])
    @login_required
    def add_operation():
        user = get_current_user()
        assert user is not None

        if request.method == "GET":
            return render_template("add_operation.html")

        payload = get_payload()
        requested_user_id = payload.get("user_id")
        operation_type = normalize_operation_type(payload.get("type_operation", ""))
        raw_amount = payload.get("sum", "")
        raw_date = str(payload.get("date", "")).strip()

        if requested_user_id and str(requested_user_id) != str(user.id):
            if wants_json():
                return json_error("FORBIDDEN USER ID", 403)
            flash("Нельзя добавить операцию для другого пользователя.", "error")
            return redirect(url_for("add_operation"))

        if operation_type not in {"INCOME", "EXPENSE"}:
            if wants_json():
                return json_error("UNKNOWN OPERATION TYPE", 400)
            flash("Тип операции должен быть доход/расход или INCOME/EXPENSE.", "error")
            return redirect(url_for("add_operation"))

        try:
            amount = parse_decimal(raw_amount)
            operation_date = datetime.strptime(raw_date, "%Y-%m-%d").date()
        except (InvalidOperation, ValueError):
            if wants_json():
                return json_error("INVALID OPERATION DATA", 400)
            flash("Проверьте сумму и дату операции.", "error")
            return redirect(url_for("add_operation"))

        operation = Operation(
            operation_date=operation_date,
            amount=amount,
            user_id=user.id,
            type_operation=operation_type,
        )
        db.session.add(operation)
        db.session.commit()

        if wants_json():
            return jsonify({"message": "OPERATION ADDED", "operation_id": operation.id}), 200

        flash("Операция успешно добавлена.", "success")
        return redirect(url_for("operations"))

    @app.route("/operations", methods=["GET"])
    @login_required
    def operations():
        user = get_current_user()
        assert user is not None

        currency = request.args.get("currency", "RUB").upper()
        if currency not in {"RUB", "USD", "EUR"}:
            if wants_json():
                return json_error("UNKNOWN CURRENCY", 400)
            flash("Допустимые валюты: RUB, USD, EUR.", "error")
            return redirect(url_for("operations", currency="RUB"))

        try:
            rate = get_rate(currency)
        except ValueError as exc:
            if wants_json():
                return json_error(str(exc), 500)
            flash(str(exc), "error")
            return redirect(url_for("operations", currency="RUB"))

        items = (
            Operation.query.filter_by(user_id=user.id)
            .order_by(Operation.operation_date.desc(), Operation.id.desc())
            .all()
        )
        serialized_operations = [
            serialize_operation(operation, currency, rate) for operation in items
        ]

        if wants_json():
            return jsonify(
                {
                    "currency": currency,
                    "operations": serialized_operations,
                }
            ), 200

        return render_template(
            "operations.html",
            operations=serialized_operations,
            currency=currency,
        )

    @app.route("/lk", methods=["GET"])
    @login_required
    def lk():
        user = get_current_user()
        assert user is not None

        operation_count = (
            db.session.query(func.count(Operation.id))
            .filter(Operation.user_id == user.id)
            .scalar()
        )

        profile = {
            "login": user.name,
            "date": user.registered_date.strftime("%d.%m.%Y"),
            "operation_count": operation_count or 0,
        }

        if wants_json():
            return jsonify(profile), 200

        return render_template("lk.html", profile=profile)

    return app


app = create_app()


if __name__ == "__main__":
    with app.app_context():
        db.create_all()
    app.run(host="0.0.0.0", port=5000, debug=True)
