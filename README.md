# 🚚 CourierX — Courier & Parcel Delivery Tracking System

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.x-blue?style=for-the-badge&logo=python" alt="Python">
  <img src="https://img.shields.io/badge/Streamlit-App-FF4B4B?style=for-the-badge&logo=streamlit" alt="Streamlit">
  <img src="https://img.shields.io/badge/SQLite-Database-003B57?style=for-the-badge&logo=sqlite" alt="SQLite">
  <img src="https://img.shields.io/badge/Pandas-Data%20Analysis-150458?style=for-the-badge&logo=pandas" alt="Pandas">
</p>

<p align="center">
  <b>A complete courier, parcel management, tracking and delivery analytics platform.</b>
</p>

<p align="center">
  Built with Python, Streamlit and SQLite.
</p>

---

## 📌 About The Project

**CourierX** is a full-featured **Courier & Parcel Delivery Tracking System** developed using **Python, Streamlit and SQLite**.

The system is designed to manage the complete lifecycle of courier parcels — starting from parcel booking and branch assignment to delivery-agent assignment, parcel tracking, status updates, reporting and analytics.

CourierX provides a centralized dashboard where administrators and staff can manage courier operations through an interactive and professional web interface.

The project combines:

- Courier Management
- Parcel Management
- Parcel Tracking
- Branch Management
- Delivery Agent Management
- User Authentication
- User Management
- Analytics
- Reporting
- Notifications
- QR Tracking
- Shipping Receipts
- Audit Logging

---

# 🎯 Project Objectives

The main objective of CourierX is to provide a centralized system for managing courier and parcel delivery operations.

### Major objectives:

- 📦 Manage parcel bookings efficiently
- 🔎 Track parcels using tracking IDs
- 🏢 Manage courier branches
- 🛵 Manage delivery agents
- 👤 Assign parcels to delivery agents
- 🔐 Provide secure user authentication
- 📊 Analyze courier operations
- 📑 Generate professional reports
- 🔔 Identify important delivery notifications
- 📱 Support QR-based parcel identification
- 🧾 Generate shipping receipts
- 🛡️ Maintain an audit trail of important activities

---

# ✨ Features

## 📊 Dashboard

The CourierX dashboard provides an overview of courier operations.

It displays important metrics such as:

- Total Parcels
- Delivered Parcels
- In-Transit Parcels
- Delayed Parcels
- Booked Parcels
- Revenue
- Delivery Rate
- Active Agents
- Branch Information
- Operational Summary

The dashboard provides a quick overview of the current system state.

---

# 📦 Parcel Booking

CourierX allows staff to create new parcel bookings.

### Parcel information includes:

- Sender Name
- Sender Phone
- Sender Address
- Receiver Name
- Receiver Phone
- Receiver Address
- Parcel Type
- Weight
- Shipping Charge
- Booking Branch
- Destination Branch
- Expected Delivery Date
- Notes

A unique **Tracking ID** is automatically generated for every parcel.

---

# 🔎 Parcel Tracking

Users can track parcels using their unique tracking ID.

The tracking module provides:

- Tracking ID
- Current Status
- Current Location
- Sender Information
- Receiver Information
- Booking Branch
- Destination Branch
- Current Branch
- Delivery Agent
- Expected Delivery Date
- Shipping Charge
- Tracking History

### Supported parcel statuses:

```text
Booked
In Transit
Delayed
Delivered