"use client"

import type React from "react"

import { useState, useEffect } from "react"
import { read, utils } from "xlsx"
import { MapPin, ExternalLink, Search } from "lucide-react"
import { Button } from "@/components/ui/button"
import { Input } from "@/components/ui/input"
import { Card, CardContent, CardDescription, CardFooter, CardHeader, CardTitle } from "@/components/ui/card"
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select"
import { Badge } from "@/components/ui/badge"
import { Switch } from "@/components/ui/switch"
import { Label } from "@/components/ui/label"

// Temple interface
interface Temple {
  Name: string
  Area: string
  "Maps Link": string
  Latitude: number
  Longitude: number
  Days: string
  visited?: boolean
}

export default function TempleTracker() {
  const [temples, setTemples] = useState<Temple[]>([])
  const [filteredTemples, setFilteredTemples] = useState<Temple[]>([])
  const [areas, setAreas] = useState<string[]>([])
  const [days, setDays] = useState<string[]>([])
  const [searchQuery, setSearchQuery] = useState("")
  const [selectedArea, setSelectedArea] = useState("all")
  const [selectedDay, setSelectedDay] = useState("all")
  const [showVisitedOnly, setShowVisitedOnly] = useState(false)
  const [isLoading, setIsLoading] = useState(false)
  const [fileUploaded, setFileUploaded] = useState(false)

  // Load visited status from localStorage on initial load
  useEffect(() => {
    if (temples.length > 0) {
      const visitedStatus = localStorage.getItem("visitedTemples")
      if (visitedStatus) {
        const visitedMap = JSON.parse(visitedStatus)
        const updatedTemples = temples.map((temple) => ({
          ...temple,
          visited: visitedMap[temple.Name] || false,
        }))
        setTemples(updatedTemples)
        applyFilters(updatedTemples, searchQuery, selectedArea, selectedDay, showVisitedOnly)
      }
    }
  }, [fileUploaded])

  // Apply filters whenever filter criteria change
  useEffect(() => {
    applyFilters(temples, searchQuery, selectedArea, selectedDay, showVisitedOnly)
  }, [searchQuery, selectedArea, selectedDay, showVisitedOnly])

  // Handle file upload
  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0]
    if (!file) return

    setIsLoading(true)

    try {
      const data = await file.arrayBuffer()
      const workbook = read(data)
      const worksheet = workbook.Sheets[workbook.SheetNames[0]]
      const jsonData = utils.sheet_to_json<Temple>(worksheet)

      // Extract unique areas and days
      const uniqueAreas = Array.from(new Set(jsonData.map((temple) => temple.Area))).sort()
      const uniqueDays = Array.from(new Set(jsonData.map((temple) => temple.Days))).sort()
      setAreas(uniqueAreas)
      setDays(uniqueDays)

      // Load visited status from localStorage
      const visitedStatus = localStorage.getItem("visitedTemples")
      let visitedMap = {}

      if (visitedStatus) {
        visitedMap = JSON.parse(visitedStatus)
      }

      // Apply visited status to temples
      const templesWithVisitedStatus = jsonData.map((temple) => ({
        ...temple,
        visited: visitedMap[temple.Name] || false,
      }))

      setTemples(templesWithVisitedStatus)
      setFilteredTemples(templesWithVisitedStatus)
      setFileUploaded(true)
    } catch (error) {
      console.error("Error reading Excel file:", error)
      alert("Error reading Excel file. Please make sure it's a valid Excel file.")
    } finally {
      setIsLoading(false)
    }
  }

  // Apply filters to temples
  const applyFilters = (allTemples: Temple[], query: string, area: string, day: string, visitedOnly: boolean) => {
    let filtered = [...allTemples]

    // Filter by search query
    if (query) {
      filtered = filtered.filter(
        (temple) =>
          temple.Name.toLowerCase().includes(query.toLowerCase()) ||
          temple.Area.toLowerCase().includes(query.toLowerCase()),
      )
    }

    // Filter by area
    if (area && area !== "all") {
      filtered = filtered.filter((temple) => temple.Area === area)
    }

    // Filter by day
    if (day && day !== "all") {
      filtered = filtered.filter((temple) => temple.Days === day)
    }

    // Filter by visited status
    if (visitedOnly) {
      filtered = filtered.filter((temple) => temple.visited)
    }

    setFilteredTemples(filtered)
  }

  // Toggle visited status
  const toggleVisited = (templeName: string) => {
    const updatedTemples = temples.map((temple) => {
      if (temple.Name === templeName) {
        return { ...temple, visited: !temple.visited }
      }
      return temple
    })

    setTemples(updatedTemples)

    // Update localStorage
    const visitedMap = updatedTemples.reduce(
      (acc, temple) => {
        acc[temple.Name] = temple.visited || false
        return acc
      },
      {} as Record<string, boolean>,
    )

    localStorage.setItem("visitedTemples", JSON.stringify(visitedMap))

    // Re-apply filters
    applyFilters(updatedTemples, searchQuery, selectedArea, selectedDay, showVisitedOnly)
  }

  return (
    <div className="container mx-auto px-4 py-8 max-w-6xl">
      <div className="text-center mb-8">
        <h1 className="text-3xl font-bold mb-2">Bangalore Temple Tracker</h1>
        <p className="text-muted-foreground">
          Upload your "Temples In Bangalore" Excel sheet and track your temple visits
        </p>
      </div>

      {!fileUploaded ? (
        <Card className="mx-auto max-w-md">
          <CardHeader>
            <CardTitle>Upload Excel File</CardTitle>
            <CardDescription>Upload your "Temples In Bangalore" Excel sheet to get started</CardDescription>
          </CardHeader>
          <CardContent>
            <div className="flex flex-col items-center justify-center p-8 border-2 border-dashed rounded-lg">
              <Input
                type="file"
                accept=".xlsx, .xls"
                onChange={handleFileUpload}
                className="max-w-xs"
                disabled={isLoading}
              />
              {isLoading && <p className="mt-4">Loading data...</p>}
            </div>
          </CardContent>
        </Card>
      ) : (
        <>
          <div className="flex flex-col md:flex-row gap-4 mb-6">
            <div className="flex-1">
              <div className="relative">
                <Search className="absolute left-2.5 top-2.5 h-4 w-4 text-muted-foreground" />
                <Input
                  type="search"
                  placeholder="Search temples by name or area..."
                  className="pl-8"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                />
              </div>
            </div>
            <div className="flex flex-col sm:flex-row gap-4">
              <Select value={selectedArea} onValueChange={setSelectedArea}>
                <SelectTrigger className="w-full sm:w-[180px]">
                  <SelectValue placeholder="Filter by area" />
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value="all">All Areas</SelectItem>
                  {areas.map((area) => (
                    <SelectItem key={area} value={area}>
                      {area}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>

              <Select value={selectedDay} onValueChange={setSelectedDay}>
                <SelectTrigger className="w-full sm:w-[180px]">
                  <SelectValue placeholder="Filter by day" />
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value="all">All Days</SelectItem>
                  {days.map((day) => (
                    <SelectItem key={day} value={day}>
                      {day}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>

              <div className="flex items-center space-x-2">
                <Switch id="visited-filter" checked={showVisitedOnly} onCheckedChange={setShowVisitedOnly} />
                <Label htmlFor="visited-filter">Visited only</Label>
              </div>

              <Button
                variant="outline"
                onClick={() => {
                  setSearchQuery("")
                  setSelectedArea("all")
                  setSelectedDay("all")
                  setShowVisitedOnly(false)
                }}
              >
                Reset Filters
              </Button>
            </div>
          </div>

          <div className="mb-4">
            <p className="text-sm text-muted-foreground">
              Showing {filteredTemples.length} of {temples.length} temples
            </p>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
            {filteredTemples.map((temple) => (
              <Card key={temple.Name} className={temple.visited ? "border-green-500 border-2" : ""}>
                <CardHeader className="pb-2">
                  <div className="flex justify-between items-start">
                    <CardTitle className="text-lg">{temple.Name}</CardTitle>
                    <Badge variant={temple.visited ? "success" : "outline"}>
                      {temple.visited ? "Visited" : "Not Visited"}
                    </Badge>
                  </div>
                  <CardDescription className="flex items-center gap-1">
                    <MapPin className="h-3 w-3" /> {temple.Area}
                  </CardDescription>
                </CardHeader>
                <CardContent>
                  {temple.Days && (
                    <p className="text-sm mb-2">
                      <span className="font-medium">Days:</span> {temple.Days}
                    </p>
                  )}
                  <div className="text-sm text-muted-foreground">
                    <p>
                      Lat: {temple.Latitude}, Long: {temple.Longitude}
                    </p>
                  </div>
                </CardContent>
                <CardFooter className="flex justify-between pt-2">
                  <Button variant={temple.visited ? "outline" : "default"} onClick={() => toggleVisited(temple.Name)}>
                    {temple.visited ? "Mark as Not Visited" : "Mark as Visited"}
                  </Button>
                  <Button variant="ghost" size="icon" asChild>
                    <a href={temple["Maps Link"]} target="_blank" rel="noopener noreferrer">
                      <ExternalLink className="h-4 w-4" />
                      <span className="sr-only">Open in Google Maps</span>
                    </a>
                  </Button>
                </CardFooter>
              </Card>
            ))}
          </div>
        </>
      )}
    </div>
  )
}
