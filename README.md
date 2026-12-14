# Gym and Padel Database

This project explores how to organize the data of a gym and padel facility and access it from a C++ application.

The database is stored in an Excel workbook, and the C++ implementation uses the xlnt library to load, access and save its worksheets.

## Main components

- Users, trainees, coaches, managers and other staff members.
- Classes, halls, subscriptions and workout plans.
- Relationships between trainees, coaches, classes and halls.
- A database access class using the singleton pattern and a mutex.

## Files

- [Data_Base.h](Data_Base.h): database class and public interface.
- [Data_Base.cpp](Data_Base.cpp): implementation of workbook and worksheet operations.
- `Gym_Padel_DB.xlsx`: workbook used by the application.
- The included diagram images describe the database design.

This repository focuses on the database layer rather than a complete gym management application. Building the C++ code requires the xlnt library.
